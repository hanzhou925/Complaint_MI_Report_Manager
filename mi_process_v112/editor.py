"""Resolve the actual editor, never a surrounding attachment panel or search field."""
from suite import ServiceUnavailable, origin
from settings import analysis as v2


EDITABLE = ('textarea, [contenteditable="true"], [contenteditable=""], '
            '[contenteditable="plaintext-only"], input[type="text"], [role="textbox"]')
HISTORY = ('.role-assistant, .role-user, [id$="-assistant"], [id$="-user"], '
           '.classification-dropdown__control:visible, ' + v2.PS_CLASSIFICATION_INPUT_SELECTOR + ':visible')


def normalized(value):
    return " ".join(value.split())


def text(editor):
    # A wrapper's innerText may include the names of all attachments. Only
    # inspect the input itself. Never use the placeholder as its value.
    return editor.evaluate("""el => {
        if (el.matches('input,textarea')) return el.value;
        if (!el.isContentEditable) throw new Error('Editor no longer editable');
        return el.innerText;
    }""", timeout=1600)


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


def for_prompt(scope, client):
    # Upload and classification may remount or reorder inputs. An earlier
    # nth() locator could now point to a different element.
    chat, reason = _editor(scope, client)
    if chat is None:
        raise ServiceUnavailable("上传后无法确认聊天框，已停止发送 · " + reason)
    return chat


def fill(page, editor, prompt):
    """Handle delayed rich text updates; never approve a partial prompt."""
    desired = normalized(prompt)
    if not desired or normalized(text(editor)):
        raise ValueError("聊天框已有内容或 Prompt 为空，取消发送")
    # Avoid mutating the system clipboard. The second input method is allowed
    # only when the editor is blank or contains a strict prefix of our own text.
    for attempt in range(2):
        if attempt == 0:
            try:
                editor.fill(prompt, timeout=3500)
            except Exception:
                if page.is_closed():
                    raise
        else:
            editor.focus(timeout=1500)
            editor.press("Control+a", timeout=1500)
            if not editor.evaluate("el => el.matches(':focus')", timeout=1000):
                raise ValueError("输入框焦点变化，取消发送")
            page.keyboard.insert_text(prompt)
        for _ in range(6):
            page.wait_for_timeout(150)
            value = normalized(text(editor))
            if value == desired:
                return
        if value and (len(value) < 16 or not desired.startswith(value)):
            break
    raise ValueError(f"输入内容与当前 Prompt 不一致，取消发送（预期 {len(desired)} 字，读取 {len(value)} 字）")
