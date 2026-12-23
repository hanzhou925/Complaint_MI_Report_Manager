"""Offline. Exercise the real coordinator with synthetic reports and a fake Suite."""
import sys
import tempfile
import threading
import time
import unittest
from types import SimpleNamespace
from pathlib import Path
from unittest.mock import patch

HERE = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(HERE), str(HERE.parent)]
import engine
from settings import DEMO, freeze, prepare


class FakeSession:
    def __init__(self, run):
        self.calls = []

    def request(self, worker, client, prompt, files, ids):
        self.calls.append(worker.key)
        return "synthetic response"

    def close(self):
        pass


class QueueTests(unittest.TestCase):
    def make_run(self, keys):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        cfg = {**DEMO, "mode": "live", "order": keys, "sections": keys}
        return engine.Coordinator(freeze(cfg, Path(tmp.name), False), FakeSession)

    def test_calculate_in_parallel_then_serialize_entire_sections(self):
        for order in (["highlights", "journeys", "cpk", "analysis"],
                      ["analysis", "cpk", "journeys", "highlights"]):
            with self.subTest(order=order):
                run = self.make_run(order)
                start = threading.Barrier(4, timeout=5)
                ai = [k for k in order if k != "cpk"]
                def generate(w):
                    start.wait()
                    if w.key == ai[0]:
                        deadline = time.monotonic() + 5
                        parts = run.state["parts"]
                        while not all(parts[k]["status"] == "queued" for k in ai[1:]):
                            self.assertLess(time.monotonic(), deadline)
                            time.sleep(.02)
                        self.assertFalse(run.state["timings"])
                        self.assertFalse(run.session.calls)
                    if w.key != "cpk":
                        w.ask(None, "batch one", [], None)
                        time.sleep(.05)
                        w.ask(None, "batch two", [], None)
                    output = w.dest/"report.html"
                    output.write_text("synthetic", encoding="utf-8")
                    return output
                with patch.object(engine.Worker, "generate", generate):
                    run.execute()
                self.assertEqual(run.state["status"], "completed", run.state["events"])
                self.assertEqual(run.session.calls, [k for k in ai for _ in range(2)])
                self.assertEqual(len(run.state["timings"]), 6)
                self.assertFalse(run.ai_order)

    def test_interrupted_or_blocked_queue_does_not_send(self):
        run = self.make_run(["highlights", "journeys", "cpk", "analysis"])
        run.ai_order = ["highlights", "journeys"]
        run.attempt = run.path
        run.session = FakeSession(run)
        w = engine.Worker(run, "journeys")
        run.stop.set()
        with self.assertRaises(engine.Interrupted):
            w.ask(None, "synthetic", [], None)
        run.stop.clear()
        run.suite_status("blocked", "not ready")
        with self.assertRaisesRegex(engine.ServiceUnavailable, "尚未调用"):
            w.ask(None, "synthetic", [], None)
        self.assertFalse(run.session.calls)
        self.assertFalse(run.state["timings"])

    def test_no_reupload_on_prompt_stage_error(self):
        run = self.make_run(["highlights", "journeys", "cpk", "analysis"])
        session = engine.Session(run)
        w = SimpleNamespace(label="Test")
        run.wait = lambda seconds: self.fail("Attempted an automatic retry after upload")
        for failure in [{"type":"error", "message":"editor unavailable"}, EOFError("closed")]:
            session.blocked = ""
            messages = [{"type":"status","status":"prompt","message":"ready"}, failure]
            with patch.object(session, "_start"), patch.object(session,"_write") as write, \
                    patch.object(session,"_read",side_effect=messages):
                with self.assertRaisesRegex(engine.ServiceUnavailable, "停止自动重传"):
                    session._request(w, {}, None)
                write.assert_called_once()
            self.assertEqual(run.state["suite"], "blocked")

    def test_empty_prompt_rejected_before_launch(self):
        run = self.make_run(["highlights", "journeys", "cpk", "analysis"])
        session = engine.Session(run)
        with self.assertRaisesRegex(ValueError, "未提供 Prompt"):
            session.request(SimpleNamespace(label="Test"), None, "   ", [], None)
        self.assertIsNone(session.process)

    def test_only_selected_config_is_required(self):
        cfg = {**DEMO, "mode": "live", "sections": ["journeys"],
               "highlights": "", "cpk": "", "analysis": "unused.json"}
        self.assertEqual(prepare(cfg, False)[0]["sections"], ["journeys"])
        with self.assertRaises(ValueError):
            prepare({**cfg, "journeys": ""}, False)


if __name__ == "__main__":
    unittest.main()
