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

    def test_timeout_never_proceeds(self):
        self.page.set_content("<input type=password>")
        with self.assertRaises(ServiceUnavailable):
            self.session._ready(self.client, self.page, self.worker, 1)
        self.assertNotIn("ready", self.events)


if __name__ == "__main__":
    unittest.main()
