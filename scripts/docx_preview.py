#!/usr/bin/env python3
"""
dsh-officecli Word COM 隔离导出脚本（设计稿 §7.2 / T17）。

公共调用：
    python scripts/docx_preview.py <工作副本.docx> --out <独占输出.pdf> --timeout-ms 30000

约束：
- 仅通过 DispatchEx("Word.Application") 启动全新独立进程，绝不使用 Dispatch 附着用户 Word。
- 打开文档前设置 Visible=False、DisplayAlerts=0、AutomationSecurity=3；只读、不加最近列表、
  不更新外部链接打开工作副本 -> ExportAsFixedFormat(pdf, 17) -> Close(SaveChanges=0) -> Quit。
- 独立 Python 监护进程监督 COM worker；worker 在打开文档前回传本次新建 Word 进程的归属
  （PID、创建时间、可执行文件、窗口句柄）。超时/取消/异常时仅按已核对归属的 PID 清理，
  绝不按进程名批量结束；无 PID 证明时在结果 JSON 中报告 cleanupRisk。
- 标准输出仅一条结果 JSON；错误以非零退出码结束。
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from typing import Any, Callable, Optional

DEFAULT_TIMEOUT_MS = 30000
REQUIRED_PYWIN32_MODULES = (
    "win32com.client",
    "pythoncom",
    "win32process",
    "win32gui",
    "win32api",
    "pywintypes",
)
STILL_ACTIVE = 259
PROCESS_QUERY_INFORMATION = 0x0400
PROCESS_VM_READ = 0x0010
PROCESS_TERMINATE = 0x0001
OWNERSHIP_WINDOW_WAIT_SECONDS = 2.0
OWNERSHIP_WINDOW_POLL_SECONDS = 0.05


class WordPreviewError(Exception):
    def __init__(self, code: str, message: str, cleanup_risk: bool = False):
        super().__init__(message)
        self.code = code
        self.message = message
        self.cleanup_risk = cleanup_risk


def _configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def emit_json(payload: dict[str, Any]) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    sys.stdout.flush()


def emit_worker_event(payload: dict[str, Any]) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=True, separators=(",", ":")) + "\n")
    sys.stdout.flush()


def is_ascii_path(value: str) -> bool:
    return all(ord(ch) < 128 for ch in value)


def check_environment() -> None:
    if sys.platform != "win32":
        raise WordPreviewError("word-isolation-unavailable", "Word COM 预览仅在 Windows 上可用")
    missing = [mod for mod in REQUIRED_PYWIN32_MODULES if importlib.util.find_spec(mod) is None]
    if missing:
        raise WordPreviewError(
            "word-isolation-unavailable",
            "缺少 pywin32 依赖：" + ", ".join(missing),
        )
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            pass
    except Exception as exc:  # pragma: no cover - 依赖本机注册表
        raise WordPreviewError(
            "word-isolation-unavailable",
            f"未检测到可用的 Word COM 注册：{exc}",
        )
    return None


def create_isolated_workdir(temp_base: Optional[str] = None) -> str:
    candidates: list[str] = []
    for raw in (
        temp_base if temp_base is not None else tempfile.gettempdir(),
        os.environ.get("TEMP"),
        os.environ.get("TMP"),
        os.environ.get("LOCALAPPDATA"),
    ):
        if raw and raw not in candidates:
            candidates.append(raw)
    errors: list[str] = []
    for base in candidates:
        native = os.path.abspath(base)
        if not is_ascii_path(native):
            errors.append(f"非 ASCII 路径：{native}")
            continue
        try:
            os.makedirs(native, exist_ok=True)
            workdir = tempfile.mkdtemp(prefix="dsh-officecli-word-", dir=native)
        except Exception as exc:
            errors.append(f"{native}: {exc}")
            continue
        native_dir = os.path.abspath(workdir)
        if not is_ascii_path(native_dir):
            shutil.rmtree(native_dir, ignore_errors=True)
            errors.append(f"临时目录非 ASCII：{native_dir}")
            continue
        probe = os.path.join(native_dir, "probe.tmp")
        try:
            with open(probe, "x", encoding="utf-8") as fh:
                fh.write("ok")
            os.remove(probe)
        except Exception as exc:
            shutil.rmtree(native_dir, ignore_errors=True)
            errors.append(f"不可写：{exc}")
            continue
        return native_dir
    detail = "；".join(errors) if errors else "没有候选临时目录"
    raise WordPreviewError("word-isolation-unavailable", f"无法创建可写的纯 ASCII 临时目录：{detail}")


def copy_draft_to_workdir(input_path: str, workdir: str) -> str:
    if not isinstance(input_path, str) or input_path.strip() == "":
        raise WordPreviewError("invalid-argument", "缺少工作副本路径")
    abs_input = os.path.abspath(input_path)
    if os.path.splitext(abs_input)[1].lower() != ".docx":
        raise WordPreviewError("invalid-argument", "Word 预览仅接受 .docx 工作副本")
    if not os.path.isfile(abs_input):
        raise WordPreviewError("input-not-found", f"找不到工作副本：{abs_input}")
    dest = os.path.join(workdir, "input.docx")
    if os.path.exists(dest):
        raise WordPreviewError("word-isolation-unavailable", "临时工作副本路径已被占用")
    try:
        shutil.copyfile(abs_input, dest)
    except Exception as exc:
        raise WordPreviewError("input-copy-failed", f"复制工作副本失败：{exc}")
    return os.path.abspath(dest)


def validate_output_target(out_path: str) -> str:
    if not isinstance(out_path, str) or out_path.strip() == "":
        raise WordPreviewError("invalid-argument", "缺少输出路径")
    abs_out = os.path.abspath(out_path)
    if os.path.exists(abs_out):
        raise WordPreviewError("output-exists", "输出路径已存在，拒绝覆盖")
    parent = os.path.dirname(abs_out)
    if not parent:
        raise WordPreviewError("invalid-argument", "输出路径缺少父目录")
    try:
        os.makedirs(parent, exist_ok=True)
    except Exception as exc:
        raise WordPreviewError("output-not-writable", f"无法创建输出目录：{exc}")
    if not os.path.isdir(parent):
        raise WordPreviewError("output-not-writable", f"输出父路径不是目录：{parent}")
    return abs_out


# ------------------------------ Word COM worker ------------------------------


def dispatch_word() -> Any:
    """始终使用 DispatchEx 启动全新独立 Word 进程，绝不使用 Dispatch。"""
    import win32com.client

    return win32com.client.DispatchEx("Word.Application")


def snapshot_word_pids() -> set[int]:
    import win32api
    import win32process

    pids: set[int] = set()
    try:
        raw_pids = win32process.EnumProcesses()
    except Exception:
        return pids
    for pid in raw_pids:
        try:
            pid_int = int(pid)
        except Exception:
            continue
        if pid_int <= 0:
            continue
        handle = None
        try:
            handle = win32api.OpenProcess(PROCESS_QUERY_INFORMATION | PROCESS_VM_READ, False, pid_int)
            image = str(win32process.GetModuleFileNameEx(handle, 0))
            if os.path.basename(image).lower() == "winword.exe":
                pids.add(pid_int)
        except Exception:
            pass
        finally:
            if handle is not None:
                try:
                    win32api.CloseHandle(handle)
                except Exception:
                    pass
    return pids


def _read_process_identity(pid: int, hwnd: Optional[int]) -> Optional[dict[str, Any]]:
    import win32api
    import win32gui
    import win32process

    try:
        handle = win32api.OpenProcess(PROCESS_QUERY_INFORMATION | PROCESS_VM_READ, False, int(pid))
    except Exception:
        return None
    try:
        code = win32process.GetExitCodeProcess(handle)
        times = win32process.GetProcessTimes(handle)
        creation = times["CreationTime"]
        creation_ms = int(round(creation.timestamp() * 1000))
        exe_path = str(win32process.GetModuleFileNameEx(handle, 0))
        hwnd_pid = 0
        if isinstance(hwnd, int) and hwnd > 0:
            try:
                if win32gui.IsWindow(hwnd):
                    _tid, owner_pid = win32process.GetWindowThreadProcessId(hwnd)
                    hwnd_pid = int(owner_pid)
            except Exception:
                hwnd_pid = 0
        return {
            "alive": code == STILL_ACTIVE,
            "creation_time_ms": creation_ms,
            "exe_path": exe_path,
            "hwnd_pid": hwnd_pid,
        }
    except Exception:
        return None
    finally:
        try:
            win32api.CloseHandle(handle)
        except Exception:
            pass


def enum_top_level_window_pids() -> list[tuple[int, int]]:
    import win32gui
    import win32process

    result: list[tuple[int, int]] = []

    def callback(hwnd: int, _extra: Any) -> bool:
        try:
            _tid, pid = win32process.GetWindowThreadProcessId(hwnd)
            result.append((int(hwnd), int(pid)))
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(callback, None)
    except Exception:
        pass
    return result


def window_title(hwnd: int) -> str:
    import win32gui

    try:
        return str(win32gui.GetWindowText(hwnd))
    except Exception:
        return ""


def _match_owned_identity(owned: Any, identity: Any) -> bool:
    if not isinstance(owned, dict) or not isinstance(identity, dict):
        return False
    if identity.get("alive") is not True:
        return False
    pid = owned.get("pid")
    if not isinstance(pid, int) or pid <= 0:
        return False
    if identity.get("creation_time_ms") != owned.get("creation_time_ms"):
        return False
    expected = owned.get("exe_path")
    actual = identity.get("exe_path")
    if not isinstance(expected, str) or not isinstance(actual, str) or not expected or not actual:
        return False
    if os.path.basename(actual).lower() != "winword.exe":
        return False
    if os.path.normcase(os.path.normpath(actual)) != os.path.normcase(os.path.normpath(expected)):
        return False
    hwnd = owned.get("hwnd")
    if not isinstance(hwnd, int) or isinstance(hwnd, bool) or hwnd <= 0:
        return False
    if identity.get("hwnd_pid") != pid:
        return False
    return True


def verify_owned_process(
    owned: Any,
    identity_fn: Optional[Callable[[dict[str, Any]], Optional[dict[str, Any]]]] = None,
) -> bool:
    if not isinstance(owned, dict):
        return False
    reader = identity_fn or (lambda item: _read_process_identity(item["pid"], item.get("hwnd")))
    try:
        identity = reader(owned)
    except Exception:
        return False
    return _match_owned_identity(owned, identity)


def _terminate_owned_win32(owned: dict[str, Any]) -> bool:
    import win32api
    import win32gui
    import win32process

    try:
        pid = int(owned["pid"])
    except Exception:
        return False
    try:
        handle = win32api.OpenProcess(
            PROCESS_QUERY_INFORMATION | PROCESS_VM_READ | PROCESS_TERMINATE,
            False,
            pid,
        )
    except Exception:
        return False
    try:
        try:
            if win32process.GetExitCodeProcess(handle) != STILL_ACTIVE:
                return False
            times = win32process.GetProcessTimes(handle)
            creation_ms = int(round(times["CreationTime"].timestamp() * 1000))
            exe_path = str(win32process.GetModuleFileNameEx(handle, 0))
            hwnd_pid = 0
            hwnd = owned.get("hwnd")
            if isinstance(hwnd, int) and hwnd > 0:
                try:
                    if win32gui.IsWindow(hwnd):
                        _tid, owner_pid = win32process.GetWindowThreadProcessId(hwnd)
                        hwnd_pid = int(owner_pid)
                except Exception:
                    hwnd_pid = 0
            identity = {
                "alive": True,
                "creation_time_ms": creation_ms,
                "exe_path": exe_path,
                "hwnd_pid": hwnd_pid,
            }
        except Exception:
            return False
        if not _match_owned_identity(owned, identity):
            return False
        win32api.TerminateProcess(handle, 1)
        return True
    except Exception:
        return False
    finally:
        try:
            win32api.CloseHandle(handle)
        except Exception:
            pass


def terminate_owned_word(
    owned: Any,
    identity_fn: Optional[Callable[[dict[str, Any]], Optional[dict[str, Any]]]] = None,
    kill_fn: Optional[Callable[[int], Any]] = None,
) -> bool:
    """仅回收已核对归属的 Word 实例；身份不符或未验证时绝不调用 kill。"""
    if identity_fn is not None or kill_fn is not None:
        if not verify_owned_process(owned, identity_fn=identity_fn):
            return False
        if kill_fn is not None:
            kill_fn(owned["pid"])
            return True
    return _terminate_owned_win32(owned)


def _owned_may_still_run(owned: Any) -> bool:
    if not isinstance(owned, dict):
        return True
    try:
        identity = _read_process_identity(owned["pid"], owned.get("hwnd"))
    except Exception:
        return True
    if not isinstance(identity, dict):
        return True
    alive = identity.get("alive")
    if alive is False:
        return False
    if alive is not True:
        return True
    # 进程仍存活。即使窗口已消失或句柄归属变化，只要创建时间与可执行文件仍指向
    # 本次认领的实例，就不能宣称已清理；只有明确的身份替换才说明原实例已退出。
    expected_creation = owned.get("creation_time_ms")
    actual_creation = identity.get("creation_time_ms")
    if not isinstance(expected_creation, int) or not isinstance(actual_creation, int):
        return True
    expected_exe = owned.get("exe_path")
    actual_exe = identity.get("exe_path")
    if not isinstance(expected_exe, str) or not isinstance(actual_exe, str):
        return True
    if not expected_exe or not actual_exe:
        return True
    if expected_creation != actual_creation:
        return False
    if os.path.normcase(os.path.normpath(actual_exe)) != os.path.normcase(os.path.normpath(expected_exe)):
        return False
    return True


def locate_owned_word(word: Any, baseline_pids: set[int], started_at_ms: int) -> dict[str, Any]:
    if word is None:
        raise WordPreviewError("word-ownership-unverified", "缺少本次 DispatchEx 返回的 Word 对象，拒绝猜测归属", cleanup_risk=True)
    try:
        original_caption = word.Caption
    except Exception as exc:
        raise WordPreviewError(
            "word-ownership-unverified",
            f"无法读取本次 Word 窗口标题，拒绝猜测归属：{exc}",
            cleanup_risk=True,
        )
    marker = f"dsh-officecli-word-{uuid.uuid4().hex}"
    try:
        try:
            word.Caption = marker
        except Exception as exc:
            raise WordPreviewError(
                "word-ownership-unverified",
                f"无法设置本次 Word 独占窗口标记，拒绝猜测归属：{exc}",
                cleanup_risk=True,
            )
        # 只认本次 DispatchEx 对象设置的随机独占标题标记；不依赖未打开文档时不可靠的
        # Hwnd/ActiveWindow，也不以“新增 PID”或任意窗口猜测归属。
        deadline = time.monotonic() + OWNERSHIP_WINDOW_WAIT_SECONDS
        matches: list[tuple[int, int]] = []
        while True:
            matches = []
            for candidate_hwnd, owner_pid in enum_top_level_window_pids():
                try:
                    candidate_hwnd = int(candidate_hwnd)
                    owner_pid = int(owner_pid)
                except Exception:
                    continue
                if candidate_hwnd <= 0:
                    continue
                if marker in window_title(candidate_hwnd):
                    matches.append((candidate_hwnd, owner_pid))
            if matches or time.monotonic() >= deadline:
                break
            time.sleep(OWNERSHIP_WINDOW_POLL_SECONDS)
        if len(matches) != 1:
            raise WordPreviewError(
                "word-ownership-unverified",
                f"未能将本次 Word 实例唯一绑定到顶层窗口（独占标记匹配 {len(matches)} 个窗口），拒绝猜测归属",
                cleanup_risk=True,
            )
        hwnd, pid = matches[0]
        if hwnd <= 0 or pid <= 0:
            raise WordPreviewError("word-ownership-unverified", "独占窗口句柄或所属 PID 无效，拒绝猜测归属", cleanup_risk=True)
        if pid in baseline_pids:
            raise WordPreviewError(
                "word-ownership-unverified",
                f"独占窗口所属 WINWORD.EXE 进程 {pid} 在本次启动前已存在，拒绝认领",
                cleanup_risk=True,
            )
        identity = _read_process_identity(pid, hwnd)
        if not isinstance(identity, dict) or identity.get("alive") is not True:
            raise WordPreviewError(
                "word-ownership-unverified",
                f"无法确认独占窗口所属 WINWORD.EXE 进程 {pid} 存活与身份",
                cleanup_risk=True,
            )
        creation_ms = identity.get("creation_time_ms")
        exe_path = identity.get("exe_path")
        if not isinstance(creation_ms, int) or not isinstance(exe_path, str) or not exe_path:
            raise WordPreviewError("word-ownership-unverified", "独占窗口对应的 Word 进程身份信息不完整", cleanup_risk=True)
        if identity.get("hwnd_pid") != pid:
            raise WordPreviewError(
                "word-ownership-unverified",
                f"独占窗口句柄未映射到进程 {pid}，拒绝认领",
                cleanup_risk=True,
            )
        if creation_ms < int(started_at_ms) - 2000:
            raise WordPreviewError(
                "word-ownership-unverified",
                f"匹配进程 {pid} 创建时间早于本次启动，疑似 PID 复用，拒绝认领",
                cleanup_risk=True,
            )
        if os.path.basename(exe_path).lower() != "winword.exe":
            raise WordPreviewError(
                "word-ownership-unverified",
                f"匹配进程 {pid} 可执行文件不是 WINWORD.EXE：{exe_path}",
                cleanup_risk=True,
            )
        owned = {
            "pid": pid,
            "creation_time_ms": creation_ms,
            "exe_path": exe_path,
            "hwnd": hwnd,
        }
        final_identity = _read_process_identity(pid, hwnd)
        if not _match_owned_identity(owned, final_identity):
            raise WordPreviewError(
                "word-ownership-unverified",
                f"WINWORD.EXE 进程 {pid} 身份复核失败（PID/创建时间/可执行文件/窗口句柄不一致）",
                cleanup_risk=True,
            )
        return owned
    finally:
        try:
            word.Caption = original_caption
        except Exception:
            pass


def _set_word_silent(word: Any) -> None:
    word.Visible = False
    word.DisplayAlerts = 0
    word.AutomationSecurity = 3
    # Documents.Open 不提供 UpdateLinks 参数；在打开前禁用自动更新外部链接。
    word.Options.UpdateLinksAtOpen = False


def export_with_word(
    docx_path: str,
    pdf_path: str,
    emit_owned: Optional[Callable[[dict[str, Any]], None]] = None,
) -> dict[str, Any]:
    emit = emit_owned or (lambda item: emit_worker_event({"event": "owned", **item}))
    baseline = snapshot_word_pids()
    started_at_ms = int(round(time.time() * 1000))
    word: Any = None
    doc: Any = None
    errors: list[str] = []
    owned: Optional[dict[str, Any]] = None
    try:
        word = dispatch_word()
        _set_word_silent(word)
        owned = locate_owned_word(word, baseline, started_at_ms)
        # 打开文档前回传所有权，确保监护进程持有可核对的自有 PID 记录。
        emit(owned)
        try:
            doc = word.Documents.Open(
                docx_path,
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                NoEncodingDialog=True,
            )
            doc.ExportAsFixedFormat(pdf_path, 17)
        except Exception as exc:
            errors.append(f"Word 导出失败：{exc}")
        finally:
            if doc is not None:
                try:
                    doc.Close(SaveChanges=0)
                except Exception as exc:
                    errors.append(f"Close 文档失败：{exc}")
            if word is not None:
                try:
                    word.Quit(SaveChanges=0)
                except Exception as exc:
                    errors.append(f"Quit Word 失败：{exc}")
    except WordPreviewError:
        if word is not None and doc is None:
            try:
                word.Quit(SaveChanges=0)
            except Exception:
                pass
        raise
    except Exception as exc:
        if word is not None and doc is None:
            try:
                word.Quit(SaveChanges=0)
            except Exception:
                pass
        raise WordPreviewError("word-dispatch-failed", f"启动 Word COM 失败：{exc}")
    if errors:
        raise WordPreviewError("word-export-failed", "；".join(errors))
    return owned or {}


def worker_main(argv: list[str]) -> int:
    try:
        if len(argv) != 3 or argv[1] != "--pdf-out":
            raise WordPreviewError("invalid-argument", "worker 参数非法")
        docx_path = argv[0]
        pdf_path = argv[2]
        if not os.path.isfile(docx_path):
            raise WordPreviewError("input-not-found", f"找不到临时工作副本：{docx_path}")
        pdf_dir = os.path.dirname(os.path.abspath(pdf_path))
        if not os.path.isdir(pdf_dir):
            raise WordPreviewError("invalid-argument", "临时 PDF 输出目录不存在")
        export_with_word(docx_path, pdf_path)
        return 0
    except WordPreviewError as exc:
        emit_worker_event({"event": "error", "code": exc.code, "message": exc.message})
        return 1
    except Exception as exc:
        emit_worker_event({"event": "error", "code": "word-export-failed", "message": str(exc)})
        return 1


# ------------------------------ 监护进程 ------------------------------


def spawn_worker_process(cmd: list[str]) -> subprocess.Popen[str]:
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    return subprocess.Popen(
        cmd,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
        creationflags=creationflags,
    )


def _parse_owned_event(event: dict[str, Any]) -> Optional[dict[str, Any]]:
    pid = event.get("pid")
    creation_ms = event.get("creation_time_ms")
    exe_path = event.get("exe_path")
    hwnd = event.get("hwnd")
    if not isinstance(pid, int) or pid <= 0:
        return None
    if not isinstance(creation_ms, int) or creation_ms <= 0:
        return None
    if not isinstance(exe_path, str) or not exe_path:
        return None
    if not isinstance(hwnd, int) or hwnd <= 0:
        return None
    return {"pid": pid, "creation_time_ms": creation_ms, "exe_path": exe_path, "hwnd": hwnd}


def monitor_worker(
    worker: Any,
    timeout_ms: int,
    cancel_event: Optional[threading.Event] = None,
    cleanup_fn: Optional[Callable[[dict[str, Any]], bool]] = None,
    poll_interval: float = 0.02,
) -> dict[str, Any]:
    owned: Optional[dict[str, Any]] = None
    error_event: Optional[dict[str, str]] = None
    stderr_parts: list[str] = []
    events: queue.Queue[tuple[str, Optional[str]]] = queue.Queue()

    def reader(stream: Any, tag: str) -> None:
        try:
            for line in iter(stream.readline, ""):
                events.put((tag, line))
        except Exception:
            pass
        finally:
            try:
                stream.close()
            except Exception:
                pass
            events.put((tag, None))

    def handle_line(tag: str, line: Optional[str]) -> None:
        nonlocal owned, error_event
        if line is None:
            return
        if tag == "err":
            stderr_parts.append(line)
            return
        text = line.strip()
        if not text:
            return
        try:
            event = json.loads(text)
        except Exception:
            return
        if not isinstance(event, dict):
            return
        if event.get("event") == "owned":
            parsed = _parse_owned_event(event)
            if parsed is not None and owned is None:
                owned = parsed
        elif event.get("event") == "error":
            error_event = {
                "code": str(event.get("code") or "word-export-failed"),
                "message": str(event.get("message") or "Word 导出失败"),
            }

    threads = [
        threading.Thread(target=reader, args=(worker.stdout, "out"), daemon=True),
        threading.Thread(target=reader, args=(worker.stderr, "err"), daemon=True),
    ]
    for thread in threads:
        thread.start()

    deadline = time.monotonic() + timeout_ms / 1000.0
    status = "exited"
    while True:
        while True:
            try:
                tag, line = events.get_nowait()
            except queue.Empty:
                break
            handle_line(tag, line)
        returncode = worker.poll()
        if returncode is not None:
            for thread in threads:
                thread.join(timeout=0.3)
            while True:
                try:
                    tag, line = events.get_nowait()
                except queue.Empty:
                    break
                handle_line(tag, line)
            break
        if cancel_event is not None and cancel_event.is_set():
            status = "cancelled"
            break
        if time.monotonic() >= deadline:
            status = "timeout"
            break
        time.sleep(poll_interval)

    killed = False
    cleanup_risk = False
    if status in ("timeout", "cancelled"):
        if owned is None:
            cleanup_risk = True
        else:
            cleaner = cleanup_fn or terminate_owned_word
            try:
                killed = bool(cleaner(owned))
            except Exception:
                killed = False
            if not killed:
                cleanup_risk = _owned_may_still_run(owned)
        if worker.poll() is None:
            try:
                worker.terminate()
            except Exception:
                pass
            try:
                worker.wait(timeout=1.0)
            except Exception:
                try:
                    worker.kill()
                except Exception:
                    pass
                try:
                    worker.wait(timeout=1.0)
                except Exception:
                    pass
        for thread in threads:
            thread.join(timeout=0.2)
        while True:
            try:
                tag, line = events.get_nowait()
            except queue.Empty:
                break
            handle_line(tag, line)
    final_rc = worker.poll()
    return {
        "status": status,
        "returncode": final_rc,
        "owned": owned,
        "error_event": error_event,
        "cleanup_killed": killed,
        "cleanup_risk": cleanup_risk,
        "stderr": "".join(stderr_parts),
    }


def _start_cancel_listener(cancel_event: threading.Event) -> None:
    def listen() -> None:
        try:
            for line in sys.stdin:
                if line.strip().lower() in ("cancel", "abort"):
                    cancel_event.set()
                    return
        except Exception:
            pass

    threading.Thread(target=listen, daemon=True).start()


def _check_pdf_file(path: str, code: str) -> int:
    try:
        info = os.stat(path)
    except Exception as exc:
        raise WordPreviewError(code, f"Word 未生成有效 PDF：{exc}")
    if not os.path.isfile(path) or info.st_size <= 0:
        raise WordPreviewError(code, "Word 生成的 PDF 为空")
    with open(path, "rb") as fh:
        header = fh.read(5)
    if header != b"%PDF-":
        raise WordPreviewError(code, "Word 输出文件不是合法 PDF（缺少 %PDF- 头）")
    return int(info.st_size)


def _publish_exclusive(source_pdf: str, out_path: str) -> int:
    created = False
    try:
        with open(out_path, "xb") as dst:
            created = True
            with open(source_pdf, "rb") as src:
                shutil.copyfileobj(src, dst)
    except FileExistsError:
        raise WordPreviewError("output-exists", "输出路径在导出期间被占用，拒绝覆盖")
    except Exception as exc:
        if created:
            try:
                os.remove(out_path)
            except Exception:
                pass
        raise WordPreviewError("output-write-failed", f"写入输出 PDF 失败：{exc}")
    return os.path.getsize(out_path)


def run_supervisor(input_path: str, out_path: str, timeout_ms: int) -> dict[str, Any]:
    if not isinstance(timeout_ms, int) or timeout_ms <= 0:
        raise WordPreviewError("invalid-argument", "timeout-ms 必须是正整数")
    abs_out = validate_output_target(out_path)
    check_environment()
    workdir = create_isolated_workdir()
    try:
        docx_copy = copy_draft_to_workdir(input_path, workdir)
        pdf_tmp = os.path.join(workdir, "export.pdf")
        worker_cmd = [
            sys.executable,
            os.path.abspath(__file__),
            "--worker",
            docx_copy,
            "--pdf-out",
            pdf_tmp,
        ]
        worker = spawn_worker_process(worker_cmd)
        cancel_event = threading.Event()
        _start_cancel_listener(cancel_event)
        result = monitor_worker(worker, timeout_ms, cancel_event=cancel_event)
        if result["status"] == "timeout":
            cleanup_risk = bool(result["cleanup_risk"])
            message = (
                f"Word 导出超时（{timeout_ms}ms）；已按已确认归属清理本次自有实例"
                if not cleanup_risk
                else f"Word 导出超时（{timeout_ms}ms）；未确认自有实例归属，未能安全清理，请人工检查残留 WINWORD.EXE"
            )
            raise WordPreviewError(
                "word-timeout",
                message,
                cleanup_risk=cleanup_risk,
            )
        if result["status"] == "cancelled":
            raise WordPreviewError(
                "aborted",
                "Word 导出已取消",
                cleanup_risk=bool(result["cleanup_risk"]),
            )
        if result["returncode"] != 0:
            owned = result.get("owned")
            cleanup_risk = False
            if owned is None:
                cleanup_risk = True
            else:
                try:
                    killed = bool(terminate_owned_word(owned))
                except Exception:
                    killed = False
                if not killed:
                    cleanup_risk = _owned_may_still_run(owned)
            event = result.get("error_event") or {}
            code = str(event.get("code") or "word-export-failed")
            message = str(event.get("message") or f"Word 导出失败（退出码 {result['returncode']}）")
            stderr = str(result.get("stderr") or "").strip()
            if stderr and not event.get("message"):
                message = f"{message}：{stderr[:300]}"
            raise WordPreviewError(code, message, cleanup_risk=cleanup_risk)
        _check_pdf_file(pdf_tmp, "word-export-failed")
        size = _publish_exclusive(pdf_tmp, abs_out)
        return {"ok": True, "output": abs_out, "bytes": size}
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


def _parse_public_args(argv: list[str]) -> argparse.Namespace:
    class Parser(argparse.ArgumentParser):
        def error(self, message: str) -> None:
            raise WordPreviewError("invalid-argument", f"参数错误：{message}")

    parser = Parser(prog="docx_preview.py", add_help=True)
    parser.add_argument("input", help="工作副本 .docx")
    parser.add_argument("--out", required=True, help="独占输出 PDF 路径")
    parser.add_argument(
        "--timeout-ms",
        type=int,
        default=DEFAULT_TIMEOUT_MS,
        help=f"硬超时毫秒（默认 {DEFAULT_TIMEOUT_MS}）",
    )
    return parser.parse_args(argv)


def main(argv: Optional[list[str]] = None) -> int:
    _configure_stdio()
    raw = list(sys.argv[1:] if argv is None else argv)
    if raw[:1] == ["--worker"]:
        return worker_main(raw[1:])
    try:
        parsed = _parse_public_args(raw)
        payload = run_supervisor(parsed.input, parsed.out, parsed.timeout_ms)
        emit_json(payload)
        return 0
    except WordPreviewError as exc:
        out: dict[str, Any] = {"ok": False, "code": exc.code, "error": exc.message}
        if exc.cleanup_risk:
            out["cleanupRisk"] = True
        emit_json(out)
        return 1
    except SystemExit:
        raise
    except Exception as exc:  # pragma: no cover - 最后一道保护
        emit_json({"ok": False, "code": "word-export-failed", "error": f"Word 导出异常：{exc}"})
        return 1


if __name__ == "__main__":
    sys.exit(main())
