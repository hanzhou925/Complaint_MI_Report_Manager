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


def text(chat):
    """Read the editable message only. UI controls are never message text."""
    value = chat.evaluate(r"""el => {
        if (el.matches('textarea,input')) return el.value;
        if (!el.isContentEditable) throw new Error('Editor no longer editable');
        const parts=[];
        function visit(n) {
            if (n.nodeType===Node.TEXT_NODE) {parts.push(n.data);return;}
            if (n.nodeType!==Node.ELEMENT_NODE) return;
            if (n.tagName==='BR') {parts.push('\n');return;}
            if (n!==el && (!n.isContentEditable || n.matches(
                'button,svg,[role=button],[aria-hidden=true],[hidden],[data-slate-placeholder=true],'
                + '[data-lexical-placeholder=true],.placeholder,[data-attachment],'
                + '[data-file-name],[data-filename],[data-testid*="attachment" i],'
                + '[class*="attachment-chip" i]'))) return;
            const block=n.matches('p,div,li,pre,blockquote');
            if (block) parts.push('\n');
            for (const c of n.childNodes) visit(c);
            if (block) parts.push('\n');
        }
        visit(el);
        return parts.join('');
    }""", timeout=1800)
    return re.sub(r"^[\s\u200b\ufeff\u2060]+|[\s\u200b\ufeff\u2060]+$", "", value)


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


def for_prompt(scope, client, chat, timeout_ms=15000, poll=None):
    """Reuse the live locator. Resolve a replacement only if the UI remounted it."""
    end = time.monotonic() + timeout_ms / 1000
    while True:
        if poll:
            poll(scope)
        try:
            if _editable(chat):
                return chat
            replacement, reason = _editor(scope, client)
            if replacement is not None:
                return replacement
        except Exception:
            if scope.is_closed():
                raise
            reason = "聊天框正在更新"
        if time.monotonic() >= end:
            raise ServiceUnavailable("输入框暂不可用，未发送，未重传附件 · " + reason)
        scope.wait_for_timeout(200)


# The caret must stay in the editor. Do not select/delete inline file controls.
_CARET = r"""el => {
    if (!el.matches(':focus')) return false;
    if (el.matches('input,textarea')) {
        el.setSelectionRange(0, el.value.length);
        return true;
    }
    const doc=el.ownerDocument, sel=doc.getSelection(), r=doc.createRange();
    const tail=el.lastChild;
    const target=tail?.nodeType===Node.ELEMENT_NODE && tail.isContentEditable
        && tail.matches('p,div') && !tail.matches('[aria-hidden=true],[hidden],.placeholder')
        ? tail : el;
    r.selectNodeContents(target);
    r.collapse(false);
    sel.removeAllRanges();sel.addRange(r);
    return el.matches(':focus') && el.contains(sel.anchorNode);
}"""


def fill(page, chat, prompt, *, progress=None, gate=None):
    """Write first. Only read the message after an input attempt, then verify it in full."""
    desired = normalized(prompt)
    if not desired:
        raise ValueError("当前工作流未提供 Prompt，取消发送")
    if gate:
        gate()
    # Use the old native fill for text fields and plain editors. An editor with
    # embedded controls needs a caret insertion so its attachments survive.
    plain = chat.evaluate("el => el.matches('textarea,input') || !el.childElementCount", timeout=1800)
    methods = ["fill", "keyboard", "insertText"] if plain else ["keyboard", "insertText"]
    actual = ""
    for method in methods:
        if gate:
            gate()
        if progress:
            progress(f"正在填写 Prompt · {method} · {len(desired)} 字")
        try:
            if method == "fill":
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
            actual = normalized(text(chat))
            if actual == desired:
                return
        # Another insertion into a partially filled rich editor would duplicate text.
        if actual:
            break
    raise ValueError(f"输入内容与当前 Prompt 不一致，取消发送（预期 {len(desired)} 字，读取 {len(actual)} 字）")
