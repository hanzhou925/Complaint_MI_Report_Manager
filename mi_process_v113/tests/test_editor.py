"""Headless Chrome. Every page request is intercepted and fulfilled locally."""
from pathlib import Path
import sys
import time
from types import SimpleNamespace
import unittest

HERE = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(HERE), str(HERE.parent)]
from playwright.sync_api import sync_playwright
import editor
from suite_worker import BrowserSession, BrowserCallbacks
from suite import ServiceUnavailable
from settings import analysis

URL = "https://local-fixture.invalid/"
CHAT = '<textarea id="core-prompt-editor"></textarea>'


class EditorTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.play = sync_playwright().start()
        cls.addClassCleanup(cls.play.stop)
        cls.browser = cls.play.chromium.launch(channel="chrome", headless=True)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        self.context = self.browser.new_context(service_workers="block")
        self.addCleanup(self.context.close)
        self.context.route("**/*", lambda route: route.fulfill(content_type="text/html", body=CHAT))
        self.page = self.context.new_page()
        self.page.goto(URL)
        self.client = analysis.ProductivitySuitePlaywrightClient(url=URL)
        self.events = []
        self.gates = []
        self.pipe = SimpleNamespace(gate=lambda kind="gate": self.gates.append(kind),
            suite_status=lambda status, msg: self.events.append(status), event=lambda text: None)
        self.session = BrowserSession(self.pipe)
        self.worker = SimpleNamespace(label="Test")

    def test_login_then_delayed_ready(self):
        self.page.set_content("""<input type=password>
            <script>
            setTimeout(()=>{ document.body.innerHTML='<p>Loading</p>'; }, 7350);
            setTimeout(()=>{ document.body.innerHTML='<div role="textbox" contenteditable="true" '
              + 'style="min-height:40px"></div><button data-testid="session-go-button">Go</button>'; }, 9000);
            </script>""")
        start = time.monotonic()
        # Bound the test independently in case readiness regresses.
        self.page.evaluate("setTimeout(()=>document.body.innerHTML='<textarea id=core-prompt-editor></textarea>',17000)")
        _, chat = self.session._ready(self.client, self.page, self.worker, 600)
        elapsed = time.monotonic() - start
        self.assertTrue(chat.is_editable())
        self.assertEqual(self.events, ["login", "checking", "ready"])
        self.assertLess(elapsed, 17)
        print(f"600s limit, editor available after 9s, ready in {elapsed:.1f}s")

    def test_visible_nested_input_and_hidden_classification(self):
        self.page.set_content("""<input hidden id="classification-select-file-1" role="combobox">
            <div data-testid="ps-id-context-editor" hidden><textarea></textarea></div>
            <div data-testid="ps-id-context-editor"><span>attachment.csv</span>
            <textarea hidden></textarea><textarea id="actual"></textarea></div>""")
        scope, chat = self.session._ready(self.client, self.page, self.worker, 8)
        self.assertEqual(chat.get_attribute("id"), "actual")
        editor.fill(scope, chat, "第一行\nSecond line")
        self.assertEqual(editor.text(chat), "第一行\nSecond line")

    def test_wrong_page_ambiguous_or_nonempty_never_ready(self):
        for markup, status in [
            (CHAT+"<input type=password>", "login"),
            (CHAT+"<div class=role-user>previous</div>", "checking"),
            (CHAT+'<input id="classification-select-file-1" role="combobox">', "checking"),
            ("<textarea placeholder='message'>draft</textarea>", "checking"),
            ("<input type=text placeholder='Search'><button aria-label=Send>Send</button>", "checking"),
            ("<textarea readonly></textarea>", "checking"),
            ("<textarea></textarea><textarea></textarea>", "checking"),
        ]:
            with self.subTest(markup=markup):
                self.page.set_content(markup)
                _, chat, state, why = editor.locate(self.page, self.client)
                self.assertIsNone(chat)
                self.assertEqual(state, status)
                self.assertTrue(why)
        self.page.goto("https://other.invalid/")
        self.assertEqual(editor.locate(self.page, self.client)[2], "login")
        self.assertFalse(self.gates)

    def test_same_origin_frame_and_custom_selector(self):
        self.page.set_content('<iframe src="/frame"></iframe>')
        scope, chat, status, _ = editor.locate(self.page, self.client)
        self.assertEqual(status, "ready")
        editor.fill(scope, chat, "frame chat")
        self.assertEqual(editor.text(chat), "frame chat")
        self.page.set_content('<textarea></textarea><textarea id="custom"></textarea>')
        self.client.chat_input_selector = "#custom"
        self.assertEqual(editor.locate(self.page, self.client)[1].get_attribute("id"), "custom")

    def test_editor_remounted_after_upload(self):
        self.page.set_content('<textarea placeholder="message"></textarea>')
        scope, _, state, _ = editor.locate(self.page, self.client)
        self.assertEqual(state, "ready")
        self.page.set_content('<textarea placeholder="Search"></textarea><textarea placeholder="message"></textarea>')
        chat = editor.for_prompt(scope, self.client)
        editor.fill(scope, chat, "only to the composer")
        self.assertEqual(self.page.locator("textarea").first.input_value(), "")
        self.assertEqual(self.page.locator("textarea").last.input_value(), "only to the composer")

    def test_empty_editor_with_hint_and_zero_width_span(self):
        self.page.set_content('<div id="core-prompt-editor" contenteditable="true" '
            'data-placeholder="Hint"><span class="placeholder">Hint</span>'
            '<span contenteditable="false">\u200b</span><p><br></p></div>')
        scope, chat, state, _ = editor.locate(self.page, self.client)
        self.assertEqual(state, "ready")
        writer = editor.PromptEditor(["file.csv"])
        writer.fill(scope, chat, "Workflow instructions")
        self.assertEqual(writer.text(chat), "Workflow instructions")

    def test_partial_prompt_never_authorized(self):
        self.page.set_content('<textarea id="core-prompt-editor" maxlength=20></textarea>')
        scope, chat, _, _ = editor.locate(self.page, self.client)
        prompt = "synthetic " * 10
        with self.assertRaisesRegex(ValueError, "不一致"):
            editor.fill(scope, chat, prompt)
        self.client._locator_text = editor.text
        worker = BrowserCallbacks(self.pipe, self.client, "analysis", "Test")
        with self.assertRaisesRegex(ValueError, "不一致"):
            worker.before_send(scope, chat, prompt)
        self.assertNotIn("authorize", self.gates)

    def test_prompt_preserves_inline_chips_and_ignores_caret_padding(self):
        self.page.set_content('<div contenteditable="true" id="core-prompt-editor">'
            '<span contenteditable="false" class="attachment-chip" title="source.csv">sou...</span>'
            '<span contenteditable="false">instructions.docx</span>'
            '<span aria-hidden="true" class="placeholder">Ask a question</span><p>\u200b\ufeff</p></div>')
        chat = editor.for_prompt(self.page, self.client)
        writer = editor.PromptEditor(["source.csv", "instructions.docx"])
        prompt = "第一行\nKeep every target. Return strict JSON."
        writer.fill(self.page, chat, prompt)
        self.assertEqual(editor.normalized(writer.text(chat)), editor.normalized(prompt))
        self.assertEqual(chat.locator("[contenteditable=false]").count(), 2)
        self.client._locator_text = writer.text
        worker = BrowserCallbacks(self.pipe, self.client, "highlights", "Test")
        worker.before_send(self.page, chat, prompt)
        self.assertEqual(self.gates.count("authorize"), 1)
        chat.locator(".attachment-chip").evaluate("el=>el.remove()")
        with self.assertRaisesRegex(ServiceUnavailable, "附件标签"):
            writer.text(chat)

    def test_unknown_chip_or_draft_stops_before_send(self):
        self.page.set_content('<div contenteditable="true" id="core-prompt-editor">'
            '<span contenteditable="false">other.csv</span><p>keep my draft</p></div>')
        chat = editor.for_prompt(self.page, self.client)
        with self.assertRaisesRegex(ServiceUnavailable, "草稿"):
            editor.PromptEditor(["expected.csv"]).fill(self.page, chat, "prompt")
        self.assertIn("keep my draft", chat.inner_text())
        self.assertNotIn("authorize", self.gates)

    def test_waits_for_enabled_editor_and_transient_hint(self):
        self.page.set_content("""<textarea id="core-prompt-editor" disabled>loading</textarea>
          <script>const t=document.querySelector("textarea");
          setTimeout(()=>t.disabled=false,650); setTimeout(()=>t.value="",1250)</script>""")
        chat = editor.for_prompt(self.page, self.client, 4500)
        editor.PromptEditor(["a.csv"]).fill(self.page, chat, "workflow instruction")
        self.assertEqual(chat.input_value(), "workflow instruction")

    def test_timeout_never_proceeds(self):
        self.page.set_content("<input type=password>")
        with self.assertRaises(ServiceUnavailable):
            self.session._ready(self.client, self.page, self.worker, 1)
        self.assertNotIn("ready", self.events)


if __name__ == "__main__":
    unittest.main()
