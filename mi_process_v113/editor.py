"""Read and fill the Suite composer, keeping inline file controls intact."""
import re
import time
from suite import ServiceUnavailable, origin
from settings import analysis as v2


EDITABLE = ('textarea, [contenteditable="true"], [contenteditable=""], '
            '[contenteditable="plaintext-only"], input[type="text"], [role="textbox"]')
MESSAGES = '.role-assistant, .role-user, [id$="-assistant"], [id$="-user"]'
HISTORY = (MESSAGES + ', .classification-dropdown__control:visible, '
           + v2.PS_CLASSIFICATION_INPUT_SELECTOR + ':visible')


def normalized(value):
    return " ".join(value.split())


# Textareas expose the real draft through value. In a rich editor, innerText can
# include uneditable file controls, the editor hint and zero-width caret fillers.
# Read only; do not remove those nodes from the live editor.
_READ = r"""(el, names) => {
    if (el.matches('textarea,input')) return {value:el.value, rich:false, files:[], hint:false};
    if (!el.isContentEditable) throw new Error('Editor no longer editable');
    const parts=[], files=[];
    let hint=false;
    function visit(n) {
        if (n.nodeType===Node.TEXT_NODE) {parts.push(n.data); return;}
        if (n.nodeType!==Node.ELEMENT_NODE) return;
        if (n.tagName==='BR') {parts.push('\n'); return;}
        if (n !== el) {
            const frozen = n.matches('[contenteditable=false]');
            const declared = el.getAttribute('data-placeholder') || el.getAttribute('aria-placeholder');
            if ((declared && n.textContent.trim() === declared && n.matches('.placeholder,[data-placeholder]')) ||
                n.matches('[data-slate-placeholder=true],[data-lexical-placeholder=true]') ||
                ((frozen || n.matches('[aria-hidden=true]')) &&
                 n.matches('[data-placeholder],.placeholder,[class*="placeholder" i],[data-testid*="placeholder" i]'))) {
                hint=true;
                return;
            }
            // Only omit a file label when tied to a confirmed upload in THIS request.
            if (frozen || n.matches('[data-attachment],[data-file-name],[data-filename],'
                + '[data-testid*="attachment" i],[class*="attachment-chip" i]')) {
                const labels=[n.textContent.trim(),n.title,n.getAttribute('data-file-name'),
                    n.getAttribute('data-filename'),n.getAttribute('aria-label')];
                n.querySelectorAll('[title],[data-file-name],[data-filename]').forEach(c=>
                    labels.push(c.title,c.getAttribute('data-file-name'),c.getAttribute('data-filename')));
                const file=names.find(f=>labels.includes(f) || [...n.childNodes].some(
                    c=>c.textContent.trim()===f));
                if (file) {files.push(file);parts.push('\n');return;}
                // Never silently ignore an unknown attachment, mention or non-editable label.
                if (/[^\s\u200b\ufeff\u2060]/.test(n.textContent) || n.querySelector('img,svg') || n.matches('img,svg')) {
                    parts.push('\n[unverified item]\n');return;
                }
            }
        }
        if (n.matches('p,div,li,pre,blockquote')) parts.push('\n');
        for (const c of n.childNodes) visit(c);
        if (n.matches('p,div,li,pre,blockquote')) parts.push('\n');
    }
    visit(el);
    return {value:parts.join(''),rich:true,files,hint};
}"""


def read_editor(locator, names=()):
    state = locator.evaluate(_READ, list(names), timeout=1800)
    # Strip caret padding only at the outer edges, never inside the Prompt.
    value = state["value"].strip()
    state["value"] = re.sub(r"^[\s\u200b\ufeff\u2060]+|[\s\u200b\ufeff\u2060]+$", "", value)
    return state


def text(editor):
    return read_editor(editor)["value"]


def _editable(locator):
    return (locator.is_visible() and locator.evaluate("""el => {
        if (!(el.matches('textarea,input[type=text],input:not([type])') || el.isContentEditable)) return false;
        if (el.disabled || el.readOnly || el.closest('[aria-disabled=true],[aria-readonly=true],[aria-hidden=true],'
            + '[role=search],[role=searchbox],[inert]')) return false;
        const label = ['id', 'name', 'aria-label', 'placeholder'].map(k => el.getAttribute(k)||'').join(' ');
        return !/search|搜索|查找|password|用户名|login|email|验证码/i.test(label);
    }""", timeout=1000))


def _matches(scope, selector):
    matches = scope.locator(selector)
    for i in range(matches.count()):
        item = matches.nth(i)
        if _editable(item):
            yield item
        elif item.is_visible():
            children = item.locator(EDITABLE)
            for j in range(children.count()):
                child = children.nth(j)
                if _editable(child):
                    yield child


def _editor(scope, client):
    # Explicit selectors and Suite-specific controls take priority. Resolve all
    # matches rather than assuming .first belongs to the visible layout.
    strong = [s for s in v2.PS_CHAT_INPUT_SELECTORS if s.startswith(("#core-prompt-editor", "#ps-id-", "[data-testid="))]
    for selector in client._candidates(client.chat_input_selector, strong):
        choices = list(_matches(scope, selector))
        if len(choices) > 1:
            return None, "有多个可编辑输入框，请在高级设置指定 chat-input-selector"
        if choices:
            return choices[0], ""
    # Never choose a generic text field on a login, search or unrelated form.
    # Require a Suite control, a visible send button, or an explicit chat hint.
    controls = scope.locator(EDITABLE)
    candidates = [controls.nth(i) for i in range(controls.count()) if _editable(controls.nth(i))]
    if len(candidates) > 1:
        return None, "有多个输入框，请在高级设置指定 chat-input-selector"
    if not candidates:
        return None, "未找到可见且可编辑的聊天框"
    edit = candidates[0]
    is_chat = edit.evaluate("""el => !!el.closest(
        '#ps-id-context-input-area, #ps-id-prompt-input-area, #ps-id-chat-input-section, '
        + '[data-testid=session-context-input-area]') || /prompt|chat|message|提问|对话|消息|提示词/i.test(
        ['id','aria-label','placeholder','data-placeholder'].map(k => el.getAttribute(k)||'').join(' '))""",
        timeout=1000)
    if not is_chat:
        for selector in client._candidates(client.send_selector, v2.PS_SEND_SELECTORS):
            if selector == "button[type='submit']" and not client.send_selector:
                continue
            buttons = scope.locator(selector)
            if any(buttons.nth(i).is_visible() for i in range(buttons.count())):
                is_chat = True
                break
    if not is_chat:
        return None, "发现普通输入框，无法确认是聊天框，请检查 chat-input-selector"
    return edit, ""


class FrameView:
    """Use the same identified frame for editor, uploads, submit and reply."""
    def __init__(self, page, frame, expected):
        self._page, self._frame, self._expected = page, frame, expected

    def _check(self):
        if (self._frame.is_detached() or origin(self._page.url) != self._expected
                or origin(self._frame.url) != self._expected):
            raise ServiceUnavailable("聊天框所在页面已切换，已暂停")
        if self._page.locator("input[type=password]:visible").count():
            raise ServiceUnavailable("已返回登录页，已暂停")

    def locator(self, *args, **kwargs):
        self._check()
        return self._frame.locator(*args, **kwargs)

    def get_by_title(self, *args, **kwargs):
        self._check()
        return self._frame.get_by_title(*args, **kwargs)

    def __getattr__(self, name):
        return getattr(self._page, name)


def locate(page, client):
    """Return (scope, editor, status, reason). Never leave the configured origin."""
    expected = origin(client.url)
    if origin(page.url) != expected:
        return None, None, "login", "尚未返回配置的 Suite 站点，请在原标签页完成登录并核对站点"
    if page.locator("input[type=password]:visible").count():
        return None, None, "login", "仍看到密码框，请在原标签页完成登录"
    scopes = [page]
    for frame in page.frames:
        if frame is not page.main_frame and origin(frame.url) == expected and frame.frame_element().is_visible():
            scopes.append(FrameView(page, frame, expected))
    found = []
    reason = ""
    for scope in scopes:
        if scope.locator("input[type=password]:visible").count():
            return None, None, "login", "仍看到密码框，请完成登录"
        editor, why = _editor(scope, client)
        if editor is not None:
            found.append((scope, editor))
        elif "多个" in why:
            return None, None, "checking", why
        elif not reason:
            reason = why
    if not found:
        return None, None, "checking", reason + "，请确认原标签页已打开新对话"
    if len(found) > 1:
        return None, None, "checking", "找到多个聊天区域，请只保留一个空白对话"
    scope, editor = found[0]
    if page.locator(HISTORY).count() or (scope is not page and scope.locator(HISTORY).count()):
        return None, None, "checking", "检测到历史消息或附件分级控件，请在原标签页新建空白对话"
    if text(editor).strip():
        return None, None, "checking", "聊天框中已有文字，请在原标签页新建空白对话"
    return scope, editor, "ready", ""


def for_prompt(scope, client, timeout_ms=15000, poll=None):
    # Upload and classification can temporarily disable or remount the editor.
    # Wait in the same document instead of starting another upload.
    end = time.monotonic() + timeout_ms / 1000
    reason = "聊天框尚未就绪"
    scope.wait_for_timeout(350)
    while True:
        if poll:
            poll(scope)
        if scope.locator(MESSAGES).count():
            raise ServiceUnavailable("上传后检测到其他消息，未发送，未自动重传附件")
        try:
            chat, reason = _editor(scope, client)
            if chat is not None and not scope.locator(v2.PS_CLASSIFICATION_INPUT_SELECTOR + ":visible").count():
                return chat
            reason = reason or "仍有附件等待分级"
        except Exception:
            if scope.is_closed():
                raise
            reason = "聊天框正在更新"
        if time.monotonic() >= end:
            raise ServiceUnavailable("上传后无法确认聊天框，未自动重传附件 · " + reason)
        scope.wait_for_timeout(250)


# Place the caret after the attachments, never select/delete a whole rich editor.
_CARET = r"""el => {
    if (!el.matches(':focus')) return false;
    if (el.matches('input,textarea')) {
        el.setSelectionRange(0, el.value.length);
        return true;
    }
    const doc=el.ownerDocument, sel=doc.getSelection(), r=doc.createRange();
    r.selectNodeContents(el);
    r.collapse(false);
    const tail=el.lastElementChild;
    if (tail && tail===el.lastChild && tail.isContentEditable && tail.matches('p, div') &&
        !tail.matches('[data-attachment],[data-filename],[data-file-name]')) {
        r.selectNodeContents(tail);
        r.collapse(false);
    }
    sel.removeAllRanges();sel.addRange(r);
    return el.matches(':focus') && el.contains(sel.anchorNode);
}"""


class PromptEditor:
    """One request only. Apply the same file-aware read at both send gates."""
    def __init__(self, names=(), progress=None, gate=None):
        self.names = tuple(names)
        self.inline = None
        self.progress = progress or (lambda message: None)
        self.gate = gate or (lambda: None)

    def read(self, chat):
        state = read_editor(chat, self.names)
        if self.inline is not None and sorted(state["files"]) != self.inline:
            raise ServiceUnavailable("输入时附件标签发生变化，已取消发送，请核对附件")
        return state

    def text(self, chat):
        return self.read(chat)["value"]

    def fill(self, page, chat, prompt):
        desired = normalized(prompt)
        if not desired:
            raise ValueError("当前工作流未提供 Prompt，取消发送")
        # Let transient hints disappear and give focus to the actual input.
        self.gate()
        chat.focus(timeout=2500)
        for _ in range(10):
            state = self.read(chat)
            if not normalized(state["value"]):
                break
            page.wait_for_timeout(200)
        else:
            raise ServiceUnavailable(
                f"上传后检测到草稿或未识别的控件（{len(state['value'])} 字），未覆盖、未发送、未自动重传附件")
        self.inline = sorted(state["files"])
        if len(self.inline) != len(set(self.inline)):
            raise ServiceUnavailable("输入框中的附件标签重复或不匹配，未发送")
        protected = bool(self.inline or state["hint"] or (state["rich"] and self.names))
        # As in the original client, try native input, keyboard input, then
        # input events. Never replace a rich editor containing file controls.
        methods = ["keyboard", "insertText"] if protected else ["fill", "keyboard", "insertText"]
        if protected and not self.inline and not state["hint"]:
            methods.append("fill")
        for method in methods:
            self.gate()
            current = self.read(chat)
            actual = normalized(current["value"])
            if actual == desired:
                return
            if actual:
                break
            self.progress(f"正在填写 Prompt · {method} · {len(desired)} 字")
            try:
                if method == "fill":
                    if current["hint"] or current["files"]:
                        continue
                    chat.fill(prompt, timeout=3500)
                else:
                    chat.focus(timeout=1800)
                    if not chat.evaluate(_CARET, timeout=1500):
                        raise ServiceUnavailable("聊天框焦点变化，未发送")
                    if method == "keyboard":
                        page.keyboard.insert_text(prompt)
                    else:
                        chat.evaluate("""(el, value) => {
                            if (!el.matches(':focus')) throw new Error('Lost focus');
                            el.ownerDocument.execCommand('insertText', false, value);
                        }""", prompt, timeout=2500)
            except Exception:
                if page.is_closed():
                    raise
            for _ in range(8):
                page.wait_for_timeout(150)
                actual = normalized(self.text(chat))
                if actual == desired:
                    return
            if actual:
                break
        raise ValueError(f"输入内容与当前 Prompt 不一致，取消发送（预期 {len(desired)} 字，读取 {len(actual)} 字）")


def fill(page, editor, prompt):
    PromptEditor().fill(page, editor, prompt)
