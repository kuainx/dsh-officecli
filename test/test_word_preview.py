"""T17：Word COM 隔离导出脚本单元测试（模拟 COM / 真正执行 Python 子进程监护，无需安装 Office）。"""
from __future__ import annotations

import contextlib
import io
import json
import os
import pathlib
import subprocess
import sys
import tempfile
import threading
import time
import types
import unittest
from unittest import mock

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import docx_preview as dp  # noqa: E402


OWNED = {
    "pid": 4242,
    "creation_time_ms": 1700000000000,
    "exe_path": r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
    "hwnd": 999,
}


class FakeOptions:
    def __init__(self, word: "FakeWord"):
        object.__setattr__(self, "_word", word)

    def __setattr__(self, name, value):
        if name == "UpdateLinksAtOpen":
            self._word.history.append((name, value))
        object.__setattr__(self, name, value)


class FakeWord:
    def __init__(
        self,
        *,
        open_error: Exception | None = None,
        export_error: Exception | None = None,
        close_error: Exception | None = None,
        quit_error: Exception | None = None,
        on_open_call=None,
        write_pdf: bool = True,
    ):
        self.history: list[tuple] = []
        self.quit_calls = 0
        self.close_calls = 0
        self.open_kwargs: dict | None = None
        self.export_args: tuple | None = None
        self.word = self
        self.documents = self
        self.open_error = open_error
        self.export_error = export_error
        self.close_error = close_error
        self.quit_error = quit_error
        self.on_open_call = on_open_call
        self.write_pdf = write_pdf
        self.Options = FakeOptions(self)
        self.Caption = "Microsoft Word"

    def __setattr__(self, name, value):
        if name in ("Visible", "DisplayAlerts", "AutomationSecurity"):
            object.__setattr__(self, name, value)
            history = self.__dict__.get("history")
            if history is not None:
                history.append((name, value))
            return
        object.__setattr__(self, name, value)

    @property
    def Documents(self):
        return self

    def Open(self, path, **kwargs):
        self.history.append(("Open", path, kwargs))
        self.open_kwargs = kwargs
        if self.on_open_call is not None:
            self.on_open_call()
        if self.open_error is not None:
            raise self.open_error
        return FakeDocument(self)

    def Quit(self, **kwargs):
        self.quit_calls += 1
        self.history.append(("Quit", kwargs))
        if self.quit_error is not None:
            raise self.quit_error


class FakeDocument:
    def __init__(self, word: FakeWord):
        self.word = word
        self.close_kwargs: dict | None = None

    def ExportAsFixedFormat(self, path, export_format):
        self.word.export_args = (path, export_format)
        self.word.history.append(("Export", path, export_format))
        if self.word.export_error is not None:
            raise self.word.export_error
        if self.word.write_pdf:
            with open(path, "wb") as fh:
                fh.write(b"%PDF-1.4\n% fake\n%%EOF\n")

    def Close(self, **kwargs):
        self.word.close_calls += 1
        self.close_kwargs = kwargs
        self.word.history.append(("Close", kwargs))
        if self.word.close_error is not None:
            raise self.word.close_error


class DispatchTests(unittest.TestCase):
    def test_dispatch_uses_dispatch_ex_only(self):
        client_mod = types.ModuleType("win32com.client")
        sentinel = object()
        calls = []

        def dispatch_ex(name):
            calls.append(name)
            return sentinel

        def dispatch_forbidden(name):
            raise AssertionError("Dispatch 绝不能用于新建隔离 Word 实例")

        client_mod.DispatchEx = dispatch_ex
        client_mod.Dispatch = dispatch_forbidden
        pkg = types.ModuleType("win32com")
        pkg.client = client_mod
        with mock.patch.dict(sys.modules, {"win32com": pkg, "win32com.client": client_mod}):
            self.assertIs(dp.dispatch_word(), sentinel)
        self.assertEqual(calls, ["Word.Application"])


class WorkerFlowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.docx = os.path.join(self.tmp.name, "input.docx")
        self.pdf = os.path.join(self.tmp.name, "export.pdf")
        with open(self.docx, "wb") as fh:
            fh.write(b"fake docx")

    def test_sets_silent_flags_before_open_and_closes_readonly(self):
        events: list[dict] = []
        word = FakeWord(on_open_call=lambda: self.assertTrue(events, "打开文档前必须已回传所有权"))

        with mock.patch.object(dp, "snapshot_word_pids", return_value={100}), mock.patch.object(
            dp, "dispatch_word", return_value=word
        ), mock.patch.object(dp, "locate_owned_word", return_value=OWNED) as locate:
            result = dp.export_with_word(self.docx, self.pdf, emit_owned=events.append)

        self.assertEqual(result, OWNED)
        self.assertEqual(events, [OWNED])
        self.assertEqual(
            word.history[:4],
            [("Visible", False), ("DisplayAlerts", 0), ("AutomationSecurity", 3), ("UpdateLinksAtOpen", False)],
        )
        self.assertEqual(word.history[4][0], "Open")
        self.assertFalse(word.Options.UpdateLinksAtOpen)
        self.assertEqual(word.open_kwargs["ConfirmConversions"], False)
        self.assertEqual(word.open_kwargs["ReadOnly"], True)
        self.assertEqual(word.open_kwargs["AddToRecentFiles"], False)
        self.assertEqual(word.open_kwargs["NoEncodingDialog"], True)
        self.assertNotIn("UpdateLinks", word.open_kwargs)
        self.assertEqual(word.export_args, (self.pdf, 17))
        self.assertEqual(word.history[-2], ("Close", {"SaveChanges": 0}))
        self.assertEqual(word.history[-1], ("Quit", {"SaveChanges": 0}))
        self.assertEqual(word.quit_calls, 1)
        self.assertEqual(word.close_calls, 1)
        self.assertEqual(locate.call_args.args[0], word)

    def test_ownership_emitted_as_worker_event_before_open(self):
        word = FakeWord()
        captured: list[dict] = []

        def emit(event):
            captured.append(event)
            if event.get("event") == "owned":
                self.assertEqual(
                    word.history,
                    [("Visible", False), ("DisplayAlerts", 0), ("AutomationSecurity", 3), ("UpdateLinksAtOpen", False)],
                )

        with mock.patch.object(dp, "snapshot_word_pids", return_value={100}), mock.patch.object(
            dp, "dispatch_word", return_value=word
        ), mock.patch.object(dp, "locate_owned_word", return_value=OWNED), mock.patch.object(
            dp, "emit_worker_event", side_effect=emit
        ):
            dp.export_with_word(self.docx, self.pdf)
        self.assertEqual(captured, [{"event": "owned", **OWNED}])

    def test_open_export_and_close_failures_still_quit(self):
        cases = [
            {"name": "open", "open_error": RuntimeError("open hang"), "has_close": False},
            {"name": "export", "export_error": RuntimeError("export hang"), "has_close": True},
            {"name": "close", "close_error": RuntimeError("close fail"), "has_close": True},
            {"name": "quit", "quit_error": RuntimeError("quit fail"), "has_close": True},
        ]
        for case in cases:
            with self.subTest(case=case["name"]):
                word = FakeWord(
                    open_error=case.get("open_error"),
                    export_error=case.get("export_error"),
                    close_error=case.get("close_error"),
                    quit_error=case.get("quit_error"),
                )
                events: list[dict] = []
                with mock.patch.object(dp, "snapshot_word_pids", return_value={100}), mock.patch.object(
                    dp, "dispatch_word", return_value=word
                ), mock.patch.object(dp, "locate_owned_word", return_value=OWNED):
                    with self.assertRaises(dp.WordPreviewError) as ctx:
                        dp.export_with_word(self.docx, self.pdf, emit_owned=events.append)
                self.assertEqual(ctx.exception.code, "word-export-failed")
                self.assertEqual(events, [OWNED])
                self.assertEqual(word.quit_calls, 1)
                self.assertEqual(word.close_calls, 1 if case["has_close"] else 0)
                if case["has_close"]:
                    self.assertEqual(word.history[-2][1], {"SaveChanges": 0})
                self.assertEqual(word.history[-1][0], "Quit")

    def test_missing_ownership_fails_before_open(self):
        word = FakeWord()
        with mock.patch.object(dp, "snapshot_word_pids", return_value={100}), mock.patch.object(
            dp, "dispatch_word", return_value=word
        ), mock.patch.object(
            dp,
            "locate_owned_word",
            side_effect=dp.WordPreviewError("word-ownership-unverified", "无新增进程", cleanup_risk=True),
        ):
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.export_with_word(self.docx, self.pdf, emit_owned=lambda _o: None)
        self.assertEqual(ctx.exception.code, "word-ownership-unverified")
        self.assertIsNone(word.open_kwargs)
        self.assertIsNone(word.export_args)
        self.assertEqual(word.quit_calls, 1)

    def test_dispatch_failure_does_not_leave_com_uncleaned(self):
        with mock.patch.object(dp, "snapshot_word_pids", return_value={100}), mock.patch.object(
            dp, "dispatch_word", side_effect=RuntimeError("DispatchEx failed")
        ):
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.export_with_word(self.docx, self.pdf, emit_owned=lambda _o: None)
        self.assertEqual(ctx.exception.code, "word-dispatch-failed")

class OwnershipTests(unittest.TestCase):
    STARTED = 1700000000000
    COM_PID = 888
    OTHER_PID = 777
    COM_HWND = 555
    OTHER_HWND = 666

    def _identity(self, pid, hwnd, *, alive=True, creation_ms=None, exe_path=None, started_ms=None):
        if pid not in (self.COM_PID, self.OTHER_PID):
            return None
        owner = self.COM_HWND if pid == self.COM_PID else self.OTHER_HWND
        base_ms = self.STARTED if started_ms is None else started_ms
        return {
            "alive": alive,
            "creation_time_ms": creation_ms if creation_ms is not None else base_ms + (100 if pid == self.COM_PID else 200),
            "exe_path": exe_path if exe_path is not None else OWNED["exe_path"],
            "hwnd_pid": pid if hwnd == owner else 0,
        }

    def _patch_windows(self, word, *, com_has_marker=True, other_has_marker=False):
        enum_windows = [(self.COM_HWND, self.COM_PID), (self.OTHER_HWND, self.OTHER_PID)]

        def title(hwnd):
            if hwnd == self.COM_HWND and com_has_marker:
                return f"{word.Caption} - Word"
            if hwnd == self.OTHER_HWND and other_has_marker:
                return f"{word.Caption} - Word"
            if hwnd == self.OTHER_HWND:
                return "Document1 - Word"
            return ""

        return enum_windows, title

    def test_unverified_pid_never_killed(self):
        kill = mock.Mock()
        bad_identities = [
            None,
            {"alive": False, "creation_time_ms": OWNED["creation_time_ms"], "exe_path": OWNED["exe_path"], "hwnd_pid": OWNED["pid"]},
            {"alive": True, "creation_time_ms": OWNED["creation_time_ms"] + 1, "exe_path": OWNED["exe_path"], "hwnd_pid": OWNED["pid"]},
            {"alive": True, "creation_time_ms": OWNED["creation_time_ms"], "exe_path": r"C:\Other\notepad.exe", "hwnd_pid": OWNED["pid"]},
            {"alive": True, "creation_time_ms": OWNED["creation_time_ms"], "exe_path": r"C:\Other\WINWORD.EXE", "hwnd_pid": OWNED["pid"]},
            {"alive": True, "creation_time_ms": OWNED["creation_time_ms"], "exe_path": OWNED["exe_path"], "hwnd_pid": OWNED["pid"] + 1},
        ]
        for identity in bad_identities:
            with self.subTest(identity=identity):
                self.assertFalse(dp.verify_owned_process(OWNED, identity_fn=lambda _o, ident=identity: ident))
                self.assertFalse(
                    dp.terminate_owned_word(
                        OWNED,
                        identity_fn=lambda _o, ident=identity: ident,
                        kill_fn=kill,
                    )
                )
                kill.assert_not_called()

    def test_matching_pid_is_killed_with_same_pid(self):
        identity = {
            "alive": True,
            "creation_time_ms": OWNED["creation_time_ms"],
            "exe_path": OWNED["exe_path"].lower(),
            "hwnd_pid": OWNED["pid"],
        }
        kill = mock.Mock()
        self.assertTrue(dp.verify_owned_process(OWNED, identity_fn=lambda _o: identity))
        self.assertTrue(dp.terminate_owned_word(OWNED, identity_fn=lambda _o: identity, kill_fn=kill))
        kill.assert_called_once_with(OWNED["pid"])

    def test_terminate_requires_positive_owned_hwnd_ownership(self):
        kill = mock.Mock()
        identity = {
            "alive": True,
            "creation_time_ms": OWNED["creation_time_ms"],
            "exe_path": OWNED["exe_path"],
            "hwnd_pid": 0,
        }
        for bad_hwnd in (None, 0, -1):
            with self.subTest(hwnd=bad_hwnd):
                owned = {**OWNED, "hwnd": bad_hwnd}
                self.assertFalse(dp.verify_owned_process(owned, identity_fn=lambda _o: identity))
                self.assertFalse(
                    dp.terminate_owned_word(owned, identity_fn=lambda _o: identity, kill_fn=kill)
                )
                kill.assert_not_called()

    def test_locate_rejects_no_new_pid_and_pid_reuse(self):
        started = 1700000000000
        word = FakeWord()
        with mock.patch.object(dp, "snapshot_word_pids", return_value={100}), mock.patch.object(
            dp, "enum_top_level_window_pids", return_value=[]
        ), mock.patch.object(dp, "window_title", return_value="", create=True), mock.patch.object(
            dp, "OWNERSHIP_WINDOW_WAIT_SECONDS", 0.0, create=True
        ):
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.locate_owned_word(word, {100}, started)
        self.assertEqual(ctx.exception.code, "word-ownership-unverified")
        self.assertTrue(ctx.exception.cleanup_risk)

        enum_windows, title = self._patch_windows(word)
        with mock.patch.object(dp, "snapshot_word_pids", return_value={100, self.OTHER_PID}), mock.patch.object(
            dp, "enum_top_level_window_pids", return_value=enum_windows
        ), mock.patch.object(
            dp,
            "_read_process_identity",
            side_effect=lambda pid, hwnd: self._identity(pid, hwnd, creation_ms=started - 5000),
        ), mock.patch.object(dp, "window_title", side_effect=title, create=True):
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.locate_owned_word(word, {100}, started)
        self.assertEqual(ctx.exception.code, "word-ownership-unverified")
        self.assertIn("PID", ctx.exception.message)

    def test_locate_binds_dispatch_object_window_when_own_pid_missed_by_snapshot(self):
        word = FakeWord()
        baseline = {100}
        enum_windows, title = self._patch_windows(word)
        seen_captions = []

        def window_title(hwnd):
            seen_captions.append(word.Caption)
            return title(hwnd)

        with mock.patch.object(dp, "snapshot_word_pids", return_value={100, self.OTHER_PID}), mock.patch.object(
            dp, "enum_top_level_window_pids", return_value=enum_windows
        ), mock.patch.object(dp, "_read_process_identity", side_effect=self._identity), mock.patch.object(
            dp, "window_title", side_effect=window_title, create=True
        ):
            owned = dp.locate_owned_word(word, baseline, self.STARTED)

        self.assertEqual(owned["pid"], self.COM_PID)
        self.assertEqual(owned["hwnd"], self.COM_HWND)
        self.assertEqual(owned["creation_time_ms"], self.STARTED + 100)
        self.assertEqual(word.Caption, "Microsoft Word")
        self.assertTrue(seen_captions)
        markers = set(seen_captions)
        self.assertNotIn("Microsoft Word", markers)
        self.assertTrue(all(isinstance(marker, str) and marker for marker in markers))

    def test_locate_rejects_unassociated_or_ambiguous_windows(self):
        started = self.STARTED
        cases = [
            {"name": "no-marker", "com_has_marker": False, "other_has_marker": False, "wait": 0.0},
            {"name": "two-marker-windows", "com_has_marker": True, "other_has_marker": True, "wait": 2.0},
        ]
        for case in cases:
            with self.subTest(case=case["name"]):
                word = FakeWord()
                enum_windows, title = self._patch_windows(
                    word,
                    com_has_marker=case["com_has_marker"],
                    other_has_marker=case["other_has_marker"],
                )
                with mock.patch.object(
                    dp, "snapshot_word_pids", return_value={100, self.OTHER_PID}
                ), mock.patch.object(dp, "enum_top_level_window_pids", return_value=enum_windows), mock.patch.object(
                    dp, "_read_process_identity", side_effect=self._identity
                ), mock.patch.object(
                    dp, "window_title", side_effect=title, create=True
                ), mock.patch.object(
                    dp, "OWNERSHIP_WINDOW_WAIT_SECONDS", case["wait"], create=True
                ):
                    with self.assertRaises(dp.WordPreviewError) as ctx:
                        dp.locate_owned_word(word, {100}, started)
                self.assertEqual(ctx.exception.code, "word-ownership-unverified")
                self.assertTrue(ctx.exception.cleanup_risk)
                self.assertEqual(word.Caption, "Microsoft Word")

    def test_locate_rejects_marker_pid_present_in_baseline(self):
        word = FakeWord()
        enum_windows, title = self._patch_windows(word)
        with mock.patch.object(
            dp, "snapshot_word_pids", return_value={100, self.OTHER_PID}
        ), mock.patch.object(dp, "enum_top_level_window_pids", return_value=enum_windows), mock.patch.object(
            dp, "_read_process_identity", side_effect=self._identity
        ), mock.patch.object(dp, "window_title", side_effect=title, create=True):
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.locate_owned_word(word, {100, self.COM_PID}, self.STARTED)
        self.assertEqual(ctx.exception.code, "word-ownership-unverified")
        self.assertTrue(ctx.exception.cleanup_risk)
        self.assertEqual(word.Caption, "Microsoft Word")

    def test_locate_rejects_identity_conflicts(self):
        started = self.STARTED
        cases = [
            {
                "name": "not-alive",
                "identity_fn": lambda pid, hwnd: self._identity(pid, hwnd, alive=False),
            },
            {
                "name": "creation-before-start",
                "identity_fn": lambda pid, hwnd: self._identity(pid, hwnd, creation_ms=started - 5000),
            },
            {
                "name": "not-winword",
                "identity_fn": lambda pid, hwnd: self._identity(pid, hwnd, exe_path=r"C:\Other\notepad.exe"),
            },
            {
                "name": "hwnd-pid-mismatch",
                "identity_fn": lambda pid, hwnd: {
                    **self._identity(pid, hwnd),
                    "hwnd_pid": self.OTHER_PID,
                },
            },
        ]
        for case in cases:
            with self.subTest(case=case["name"]):
                word = FakeWord()
                enum_windows, title = self._patch_windows(word)
                with mock.patch.object(
                    dp, "snapshot_word_pids", return_value={100, self.OTHER_PID}
                ), mock.patch.object(dp, "enum_top_level_window_pids", return_value=enum_windows), mock.patch.object(
                    dp, "_read_process_identity", side_effect=case["identity_fn"]
                ), mock.patch.object(dp, "window_title", side_effect=title, create=True):
                    with self.assertRaises(dp.WordPreviewError) as ctx:
                        dp.locate_owned_word(word, {100}, started)
                self.assertEqual(ctx.exception.code, "word-ownership-unverified")
                self.assertTrue(ctx.exception.cleanup_risk)
                self.assertEqual(word.Caption, "Microsoft Word")

    def test_locate_reverifies_identity_after_matching_window(self):
        word = FakeWord()
        enum_windows, title = self._patch_windows(word)
        calls = []

        def identity(pid, hwnd):
            calls.append((pid, hwnd))
            if len(calls) == 1:
                return self._identity(pid, hwnd)
            return {**self._identity(pid, hwnd), "creation_time_ms": self.STARTED + 999}

        with mock.patch.object(dp, "snapshot_word_pids", return_value={100, self.OTHER_PID}), mock.patch.object(
            dp, "enum_top_level_window_pids", return_value=enum_windows
        ), mock.patch.object(dp, "_read_process_identity", side_effect=identity), mock.patch.object(
            dp, "window_title", side_effect=title, create=True
        ):
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.locate_owned_word(word, {100}, self.STARTED)
        self.assertEqual(ctx.exception.code, "word-ownership-unverified")
        self.assertTrue(ctx.exception.cleanup_risk)
        self.assertGreaterEqual(len(calls), 2)
        self.assertEqual(word.Caption, "Microsoft Word")

    def test_owned_may_still_run_is_conservative(self):
        cases = [
            ("identity-none", None, True),
            ("identity-partial", {"alive": True}, True),
            ("alive-unknown", {"creation_time_ms": OWNED["creation_time_ms"], "exe_path": OWNED["exe_path"]}, True),
            (
                "window-disappeared",
                {
                    "alive": True,
                    "creation_time_ms": OWNED["creation_time_ms"],
                    "exe_path": OWNED["exe_path"],
                    "hwnd_pid": 0,
                },
                True,
            ),
            (
                "still-running-matching-core",
                {
                    "alive": True,
                    "creation_time_ms": OWNED["creation_time_ms"],
                    "exe_path": OWNED["exe_path"],
                    "hwnd_pid": OWNED["pid"] + 1,
                },
                True,
            ),
            (
                "confirmed-exited",
                {
                    "alive": False,
                    "creation_time_ms": OWNED["creation_time_ms"],
                    "exe_path": OWNED["exe_path"],
                    "hwnd_pid": 0,
                },
                False,
            ),
            (
                "pid-reused",
                {
                    "alive": True,
                    "creation_time_ms": OWNED["creation_time_ms"] + 1,
                    "exe_path": OWNED["exe_path"],
                    "hwnd_pid": 0,
                },
                False,
            ),
        ]
        for name, identity, expected in cases:
            with self.subTest(case=name):
                with mock.patch.object(dp, "_read_process_identity", return_value=identity):
                    self.assertEqual(dp._owned_may_still_run(OWNED), expected)

        with mock.patch.object(dp, "_read_process_identity", side_effect=RuntimeError("access denied")):
            self.assertTrue(dp._owned_may_still_run(OWNED))

    def test_export_with_word_binds_dispatch_object_under_competing_user_word(self):
        events: list[dict] = []
        word = FakeWord(
            on_open_call=lambda: self.assertTrue(events, "打开文档前必须已回传所有权"),
            write_pdf=False,
        )
        started_ms = int(round(time.time() * 1000))
        identity = lambda pid, hwnd: self._identity(pid, hwnd, started_ms=started_ms)

        enum_windows, title = self._patch_windows(word)
        with mock.patch.object(
            dp, "snapshot_word_pids", side_effect=[{100}, {100, self.OTHER_PID}]
        ), mock.patch.object(dp, "dispatch_word", return_value=word), mock.patch.object(
            dp, "enum_top_level_window_pids", return_value=enum_windows
        ), mock.patch.object(dp, "_read_process_identity", side_effect=identity), mock.patch.object(
            dp, "window_title", side_effect=title, create=True
        ):
            result = dp.export_with_word("fake-input.docx", "fake-export.pdf", emit_owned=events.append)

        self.assertEqual(result["pid"], self.COM_PID)
        self.assertEqual(result["hwnd"], self.COM_HWND)
        self.assertEqual(events, [result])
        self.assertEqual(word.quit_calls, 1)
        self.assertEqual(word.Caption, "Microsoft Word")

    def test_export_rejects_unassociated_window_before_open_without_kill(self):
        events: list[dict] = []
        word = FakeWord(write_pdf=False)
        started_ms = int(round(time.time() * 1000))
        identity = lambda pid, hwnd: self._identity(pid, hwnd, started_ms=started_ms)

        killed = mock.Mock()
        with mock.patch.object(
            dp, "snapshot_word_pids", side_effect=[{100}, {100, self.OTHER_PID}]
        ), mock.patch.object(dp, "dispatch_word", return_value=word), mock.patch.object(
            dp, "enum_top_level_window_pids", return_value=[(self.OTHER_HWND, self.OTHER_PID)]
        ), mock.patch.object(dp, "_read_process_identity", side_effect=identity), mock.patch.object(
            dp, "window_title", return_value="Document1 - Word", create=True
        ), mock.patch.object(
            dp, "OWNERSHIP_WINDOW_WAIT_SECONDS", 0.0, create=True
        ), mock.patch.object(dp, "terminate_owned_word", killed), mock.patch.object(
            dp, "_terminate_owned_win32", killed
        ):
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.export_with_word("fake-input.docx", "fake-export.pdf", emit_owned=events.append)

        self.assertEqual(ctx.exception.code, "word-ownership-unverified")
        self.assertTrue(ctx.exception.cleanup_risk)
        self.assertEqual(events, [])
        self.assertIsNone(word.open_kwargs)
        self.assertEqual(word.quit_calls, 1)
        killed.assert_not_called()
        self.assertEqual(word.Caption, "Microsoft Word")


class SupervisorTests(unittest.TestCase):
    def _spawn_worker(self, code: str):
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
        return subprocess.Popen(
            [sys.executable, "-c", code],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            bufsize=1,
            creationflags=creationflags,
        )

    def test_timeout_kills_only_owned_word(self):
        owned = {
            "event": "owned",
            "pid": 987654,
            "creation_time_ms": 1700000000123,
            "exe_path": r"C:\Office\WINWORD.EXE",
            "hwnd": 321,
        }
        code = (
            "import json, time\n"
            f"print(json.dumps({owned!r}), flush=True)\n"
            "time.sleep(10)\n"
        )
        proc = self._spawn_worker(code)
        killed: list[int] = []

        def cleanup(item):
            killed.append(item["pid"])
            return True

        result = dp.monitor_worker(proc, timeout_ms=200, cleanup_fn=cleanup)
        self.assertEqual(result["status"], "timeout")
        self.assertEqual(killed, [owned["pid"]])
        self.assertFalse(result["cleanup_risk"])
        self.assertIsNotNone(proc.poll())

    def test_timeout_without_ownership_reports_cleanup_risk(self):
        proc = self._spawn_worker("import time\ntime.sleep(10)\n")
        kill = mock.Mock()
        result = dp.monitor_worker(proc, timeout_ms=120, cleanup_fn=kill)
        self.assertEqual(result["status"], "timeout")
        self.assertIsNone(result["owned"])
        self.assertTrue(result["cleanup_risk"])
        kill.assert_not_called()
        self.assertIsNotNone(proc.poll())

    def test_cancel_kills_owned_word_and_reports_cancelled(self):
        owned = {
            "event": "owned",
            "pid": 987655,
            "creation_time_ms": 1700000000456,
            "exe_path": r"C:\Office\WINWORD.EXE",
            "hwnd": 322,
        }
        with tempfile.TemporaryDirectory() as tmp:
            marker = os.path.join(tmp, "owned.flag")
            code = (
                "import json, time\n"
                f"print(json.dumps({owned!r}), flush=True)\n"
                f"open({marker!r}, 'w').write('1')\n"
                "time.sleep(10)\n"
            )
            proc = self._spawn_worker(code)
            cancel = threading.Event()
            killed: list[int] = []

            def trigger():
                deadline = time.monotonic() + 5.0
                while not os.path.exists(marker) and time.monotonic() < deadline:
                    time.sleep(0.01)
                # 留出时间让监护循环读取 worker 回传的所有权事件后再取消。
                time.sleep(0.1)
                cancel.set()

            threading.Thread(target=trigger, daemon=True).start()
            result = dp.monitor_worker(
                proc,
                timeout_ms=5000,
                cancel_event=cancel,
                cleanup_fn=lambda item: killed.append(item["pid"]) or True,
            )
        self.assertEqual(result["status"], "cancelled")
        self.assertEqual(killed, [owned["pid"]])
        self.assertFalse(result["cleanup_risk"])
        self.assertIsNotNone(proc.poll())

    def test_normal_exit_reports_result_without_cleanup(self):
        owned = {
            "event": "owned",
            "pid": 987656,
            "creation_time_ms": 1700000000789,
            "exe_path": r"C:\Office\WINWORD.EXE",
            "hwnd": 323,
        }
        code = (
            "import json\n"
            f"print(json.dumps({owned!r}), flush=True)\n"
            'print(json.dumps({"event": "error", "code": "word-export-failed", "message": "x"}), flush=True)\n'
        )
        proc = self._spawn_worker(code)
        kill = mock.Mock()
        result = dp.monitor_worker(proc, timeout_ms=2000, cleanup_fn=kill)
        self.assertEqual(result["status"], "exited")
        self.assertEqual(result["returncode"], 0)
        self.assertEqual(result["owned"]["pid"], owned["pid"])
        self.assertEqual(result["error_event"], {"code": "word-export-failed", "message": "x"})
        kill.assert_not_called()


class CliTests(unittest.TestCase):
    def test_main_invalid_args_emits_single_json_and_nonzero(self):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = dp.main(["missing.docx", "--out", "out.pdf", "--timeout-ms", "0"])
        self.assertNotEqual(rc, 0)
        lines = [line for line in buf.getvalue().splitlines() if line.strip()]
        self.assertEqual(len(lines), 1)
        payload = json.loads(lines[0])
        self.assertFalse(payload["ok"])
        self.assertEqual(payload["code"], "invalid-argument")

    def test_output_exists_is_not_overwritten(self):
        with tempfile.TemporaryDirectory() as tmp:
            docx = os.path.join(tmp, "in.docx")
            out = os.path.join(tmp, "out.pdf")
            with open(docx, "wb") as fh:
                fh.write(b"docx")
            with open(out, "wb") as fh:
                fh.write(b"keep")
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp.run_supervisor(docx, out, 30000)
            self.assertEqual(ctx.exception.code, "output-exists")
            with open(out, "rb") as fh:
                self.assertEqual(fh.read(), b"keep")

    def test_non_ascii_temp_base_rejected_when_no_fallback(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad = os.path.join(tmp, "中文临时")
            env = {"TEMP": "", "TMP": "", "LOCALAPPDATA": ""}
            with mock.patch.dict(os.environ, env, clear=False):
                with self.assertRaises(dp.WordPreviewError) as ctx:
                    dp.create_isolated_workdir(temp_base=bad)
            self.assertEqual(ctx.exception.code, "word-isolation-unavailable")

    def test_publish_is_exclusive_and_validates_pdf_header(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "src.pdf")
            out = os.path.join(tmp, "out.pdf")
            with open(src, "wb") as fh:
                fh.write(b"%PDF-1.4\nbody\n%%EOF\n")
            size = dp._publish_exclusive(src, out)
            self.assertEqual(size, os.path.getsize(out))
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp._publish_exclusive(src, out)
            self.assertEqual(ctx.exception.code, "output-exists")
            bad = os.path.join(tmp, "bad.pdf")
            with open(bad, "wb") as fh:
                fh.write(b"not pdf")
            with self.assertRaises(dp.WordPreviewError) as ctx:
                dp._check_pdf_file(bad, "word-export-failed")
            self.assertEqual(ctx.exception.code, "word-export-failed")
            empty = os.path.join(tmp, "empty.pdf")
            open(empty, "wb").close()
            with self.assertRaises(dp.WordPreviewError):
                dp._check_pdf_file(empty, "word-export-failed")


if __name__ == "__main__":
    unittest.main()
