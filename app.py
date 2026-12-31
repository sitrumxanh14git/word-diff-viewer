from __future__ import annotations

import argparse
import ctypes
import json
import mimetypes
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Callable
from urllib.parse import parse_qs, unquote, urlparse

from docx_engine import (
    DocumentRegistry,
    compare_docs,
    export_diff_to_standalone_html,
    quick_similarity_summary,
)


def _resource_dir() -> Path:
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base)
    return Path(__file__).resolve().parent


APP_DIR = _resource_dir()
STATIC_DIR = APP_DIR / "static"


def _enable_dpi_awareness() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class LifecycleState:
    """Tracks browser window heartbeat for zero-zombie automatic exit."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self.started_at = time.monotonic()
        self.last_seen = self.started_at
        self.connected = False
        self.bye_at: float | None = None

    def touch(self) -> None:
        with self._lock:
            self.connected = True
            self.last_seen = time.monotonic()
            self.bye_at = None

    def mark_bye(self) -> None:
        with self._lock:
            self.bye_at = time.monotonic()

    def should_exit(self, proc_exited: bool) -> bool:
        now = time.monotonic()
        with self._lock:
            if self.bye_at is not None and (now - self.bye_at) >= 2.2:
                return True
            if self.connected and (now - self.last_seen) >= 12.0:
                return True
            if proc_exited and self.connected and (now - self.last_seen) >= 3.5:
                return True
            if not self.connected and proc_exited and (now - self.started_at) >= 10.0:
                return True
            if not self.connected and (now - self.started_at) >= 45.0:
                return True
        return False


class DialogCallbacks:
    """Thread-safe hooks for native Windows file/folder/save dialogs."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self.pick_files: Callable[[], list[str]] = self._tk_pick_files
        self.pick_folder: Callable[[], str] = self._tk_pick_folder
        self.save_html: Callable[[str], str] = self._tk_save_html
        self.last_dir: str = str(Path.home() / "Desktop")
        if not os.path.isdir(self.last_dir):
            self.last_dir = str(Path.home() / "Documents")

    def _make_tk_root(self):
        import tkinter as tk

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        root.lift()
        root.focus_force()
        return root

    def _tk_pick_files(self) -> list[str]:
        from tkinter import filedialog

        with self._lock:
            root = self._make_tk_root()
            try:
                paths = filedialog.askopenfilenames(
                    parent=root,
                    title="Chọn các file Word (.docx)",
                    initialdir=self.last_dir if os.path.isdir(self.last_dir) else str(Path.home()),
                    filetypes=[("Word Documents", "*.docx *.docm"), ("All Files", "*.*")],
                )
            finally:
                root.destroy()
            res = list(paths or [])
            if res:
                self.last_dir = str(Path(res[0]).parent)
            return res

    def _tk_pick_folder(self) -> str:
        from tkinter import filedialog

        with self._lock:
            root = self._make_tk_root()
            try:
                folder = filedialog.askdirectory(
                    parent=root,
                    title="Chọn thư mục chứa file Word (.docx)",
                    initialdir=self.last_dir if os.path.isdir(self.last_dir) else str(Path.home()),
                )
            finally:
                root.destroy()
            if folder:
                self.last_dir = folder
            return folder or ""

    def _tk_save_html(self, default_name: str) -> str:
        from tkinter import filedialog

        with self._lock:
            root = self._make_tk_root()
            try:
                path = filedialog.asksaveasfilename(
                    parent=root,
                    title="Lưu báo cáo so sánh Word (HTML)",
                    initialdir=self.last_dir if os.path.isdir(self.last_dir) else str(Path.home()),
                    initialfile=default_name,
                    defaultextension=".html",
                    filetypes=[("HTML Report", "*.html")],
                )
            finally:
                root.destroy()
            if path:
                self.last_dir = str(Path(path).parent)
            return path or ""


def create_server(
    registry: DocumentRegistry,
    dialogs: DialogCallbacks,
    host: str = "127.0.0.1",
    port: int = 0,
    is_desktop: bool = True,
    lifecycle: LifecycleState | None = None,
) -> ThreadingHTTPServer:
    class AppHandler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            return

        def _send_json(self, payload: Any, status: int = 200) -> None:
            raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(raw)

        def _send_bytes(
            self,
            data: bytes,
            content_type: str,
            status: int = 200,
            extra_headers: dict[str, str] | None = None,
        ) -> None:
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            if extra_headers:
                for k, v in extra_headers.items():
                    self.send_header(k, v)
            self.end_headers()
            self.wfile.write(data)

        def _read_json_body(self) -> dict[str, Any]:
            try:
                length = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                length = 0
            if length <= 0:
                return {}
            raw = self.rfile.read(length)
            try:
                return json.loads(raw.decode("utf-8"))
            except Exception:
                return {}

        def do_GET(self) -> None:
            parsed = urlparse(self.path)
            path = parsed.path
            qs = parse_qs(parsed.query)

            if lifecycle is not None and path in ("/", "/api/health", "/api/files"):
                lifecycle.touch()

            if path == "/" or path == "/index.html":
                self._serve_static("index.html")
                return
            if path == "/favicon.ico":
                self._serve_static("favicon.ico")
                return
            if path.startswith("/static/"):
                rel = unquote(path[len("/static/"):])
                self._serve_static(rel)
                return

            if path == "/api/health":
                self._send_json({"ok": True, "desktop": is_desktop})
                return

            if path == "/api/files":
                self._send_json({"files": registry.list_files()})
                return

            if path == "/api/preview":
                doc_id = (qs.get("id") or [""])[0]
                doc = registry.get_doc(doc_id)
                if doc is None:
                    self._send_json({"error": "Không tìm thấy tài liệu."}, status=404)
                    return
                self._send_json({
                    "id": doc.doc_id,
                    "name": doc.name,
                    "path": doc.path,
                    "stats": doc.stats,
                    "headings": doc.headings,
                    "error": doc.error,
                    "blocks": [
                        {
                            "index": b.index,
                            "kind": b.kind,
                            "level": b.level,
                            "align": b.align,
                            "text": b.text,
                            "html": b.html,
                        }
                        for b in doc.blocks
                    ],
                })
                return

            if path == "/api/compare":
                id_a = (qs.get("a") or [""])[0]
                id_b = (qs.get("b") or [""])[0]
                ignore_ws = (qs.get("ignore_ws") or ["1"])[0] != "0"
                ignore_case = (qs.get("ignore_case") or ["0"])[0] == "1"
                doc_a = registry.get_doc(id_a)
                doc_b = registry.get_doc(id_b)
                if doc_a is None or doc_b is None:
                    self._send_json({"error": "Chưa chọn đủ 2 tài liệu để so sánh."}, status=400)
                    return
                result = compare_docs(doc_a, doc_b, ignore_ws=ignore_ws, ignore_case=ignore_case)
                self._send_json(result)
                return

            if path == "/api/batch-scores":
                base_id = (qs.get("base") or [""])[0]
                ignore_ws = (qs.get("ignore_ws") or ["1"])[0] != "0"
                ignore_case = (qs.get("ignore_case") or ["0"])[0] == "1"
                base_doc = registry.get_doc(base_id)
                if base_doc is None:
                    self._send_json({"scores": {}})
                    return
                scores: dict[str, Any] = {}
                for item in registry.list_files():
                    did = item["id"]
                    other = registry.get_doc(did)
                    if other is not None:
                        scores[did] = quick_similarity_summary(
                            base_doc, other, ignore_ws=ignore_ws, ignore_case=ignore_case
                        )
                self._send_json({"base": base_id, "scores": scores})
                return

            if path.startswith("/api/media/"):
                parts = path[len("/api/media/"):].split("/", 1)
                if len(parts) != 2:
                    self.send_error(HTTPStatus.NOT_FOUND)
                    return
                doc_id, media_name = parts[0], unquote(parts[1])
                doc = registry.get_doc(doc_id)
                if doc is None or media_name not in doc.media:
                    self.send_error(HTTPStatus.NOT_FOUND)
                    return
                data, mime = doc.media[media_name]
                self._send_bytes(data, mime)
                return

            if path == "/api/export-html-download":
                id_a = (qs.get("a") or [""])[0]
                id_b = (qs.get("b") or [""])[0]
                ignore_ws = (qs.get("ignore_ws") or ["1"])[0] != "0"
                ignore_case = (qs.get("ignore_case") or ["0"])[0] == "1"
                doc_a = registry.get_doc(id_a)
                doc_b = registry.get_doc(id_b)
                if doc_a is None or doc_b is None:
                    self.send_error(HTTPStatus.BAD_REQUEST)
                    return
                diff = compare_docs(doc_a, doc_b, ignore_ws=ignore_ws, ignore_case=ignore_case)
                report = export_diff_to_standalone_html(diff).encode("utf-8")
                self._send_bytes(
                    report,
                    "text/html; charset=utf-8",
                    extra_headers={"Content-Disposition": 'attachment; filename="word_diff_report.html"'},
                )
                return

            self.send_error(HTTPStatus.NOT_FOUND)

        def do_POST(self) -> None:
            parsed = urlparse(self.path)
            path = parsed.path

            if path == "/api/ping":
                if lifecycle is not None:
                    lifecycle.touch()
                self._send_json({"ok": True})
                return

            if path == "/api/bye":
                if lifecycle is not None:
                    lifecycle.mark_bye()
                self._send_json({"ok": True})
                return

            if lifecycle is not None:
                lifecycle.touch()

            if path == "/api/pick-files":
                paths = dialogs.pick_files()
                added = registry.add_paths(paths)
                self._send_json({"added": added, "files": registry.list_files()})
                return

            if path == "/api/pick-folder":
                folder = dialogs.pick_folder()
                added = registry.add_paths([folder]) if folder else []
                self._send_json({"folder": folder, "added": added, "files": registry.list_files()})
                return

            if path == "/api/add-paths":
                body = self._read_json_body()
                raw_paths = body.get("paths") or []
                if isinstance(raw_paths, str):
                    raw_paths = [raw_paths]
                added = registry.add_paths([str(x) for x in raw_paths])
                self._send_json({"added": added, "files": registry.list_files()})
                return

            if path == "/api/upload":
                fname = unquote(self.headers.get("X-File-Name", "document.docx"))
                safe_name = Path(fname).name
                if not safe_name.lower().endswith((".docx", ".docm")):
                    self._send_json({"error": "Chỉ hỗ trợ file .docx / .docm"}, status=400)
                    return
                try:
                    length = int(self.headers.get("Content-Length", "0"))
                except ValueError:
                    length = 0
                raw = self.rfile.read(length) if length > 0 else b""
                upload_dir = Path(tempfile.gettempdir()) / "word_diff_viewer_uploads"
                upload_dir.mkdir(parents=True, exist_ok=True)
                target = upload_dir / safe_name
                target.write_bytes(raw)
                added = registry.add_paths([str(target)])
                self._send_json({"added": added, "files": registry.list_files()})
                return

            if path == "/api/remove-file":
                body = self._read_json_body()
                doc_id = str(body.get("id") or "")
                registry.remove(doc_id)
                self._send_json({"files": registry.list_files()})
                return

            if path == "/api/clear-files":
                registry.clear()
                self._send_json({"files": []})
                return

            if path == "/api/refresh":
                registry.invalidate_all()
                self._send_json({"files": registry.list_files()})
                return

            if path == "/api/open-external":
                body = self._read_json_body()
                doc_id = str(body.get("id") or "")
                mode = str(body.get("mode") or "word")
                doc = registry.get_doc(doc_id)
                if doc is None or not os.path.exists(doc.path):
                    self._send_json({"error": "Không tìm thấy file trên ổ đĩa."}, status=404)
                    return
                try:
                    if mode == "folder":
                        subprocess.Popen(["explorer", "/select,", doc.path])
                    else:
                        os.startfile(doc.path)  # type: ignore[attr-defined]
                    self._send_json({"ok": True})
                except Exception as exc:
                    self._send_json({"error": str(exc)}, status=500)
                return

            if path == "/api/export-html":
                body = self._read_json_body()
                id_a = str(body.get("a") or "")
                id_b = str(body.get("b") or "")
                ignore_ws = bool(body.get("ignore_ws", True))
                ignore_case = bool(body.get("ignore_case", False))
                doc_a = registry.get_doc(id_a)
                doc_b = registry.get_doc(id_b)
                if doc_a is None or doc_b is None:
                    self._send_json({"error": "Chưa chọn đủ 2 tài liệu."}, status=400)
                    return
                default_name = f"diff_{Path(doc_a.name).stem}_vs_{Path(doc_b.name).stem}.html"
                out_path = dialogs.save_html(default_name)
                if not out_path:
                    self._send_json({"cancelled": True})
                    return
                diff = compare_docs(doc_a, doc_b, ignore_ws=ignore_ws, ignore_case=ignore_case)
                Path(out_path).write_text(export_diff_to_standalone_html(diff), encoding="utf-8")
                self._send_json({"saved": out_path})
                return

            self.send_error(HTTPStatus.NOT_FOUND)

        def _serve_static(self, rel_path: str) -> None:
            safe = (STATIC_DIR / rel_path).resolve()
            if not str(safe).startswith(str(STATIC_DIR.resolve())) or not safe.is_file():
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            mime, _ = mimetypes.guess_type(str(safe))
            ct = mime or ("image/x-icon" if safe.suffix.lower() == ".ico" else "application/octet-stream")
            if ct.startswith("text/") or ct == "application/javascript":
                ct += "; charset=utf-8"
            self._send_bytes(safe.read_bytes(), ct)

    class FastHTTPServer(ThreadingHTTPServer):
        daemon_threads = True
        allow_reuse_address = True

    return FastHTTPServer((host, port), AppHandler)


def _find_chromium_browser() -> str | None:
    candidates = [
        os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), r"Microsoft\Edge\Application\msedge.exe"),
        os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), r"Microsoft\Edge\Application\msedge.exe"),
        os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), r"Google\Chrome\Application\chrome.exe"),
        os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), r"Google\Chrome\Application\chrome.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Google\Chrome\Application\chrome.exe"),
    ]
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return shutil.which("msedge") or shutil.which("chrome")


def run_portable_app_window(url: str, lifecycle: LifecycleState) -> int:
    """Launch a crisp native Chromium --app window using built-in Windows Edge (or Chrome) with auto-cleanup."""
    browser = _find_chromium_browser()
    profile_dir = tempfile.mkdtemp(prefix="worddiff_ui_")
    proc: subprocess.Popen | None = None
    try:
        if browser:
            cmd = [
                browser,
                f"--app={url}",
                f"--user-data-dir={profile_dir}",
                "--window-size=1420,880",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-extensions",
                "--disable-sync",
            ]
            creation = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
            proc = subprocess.Popen(cmd, creationflags=creation)
        else:
            webbrowser.open(url)

        while True:
            time.sleep(0.5)
            proc_exited = proc is not None and proc.poll() is not None
            if lifecycle.should_exit(proc_exited):
                break
        return 0
    finally:
        if proc is not None and proc.poll() is None:
            try:
                proc.terminate()
            except Exception:
                pass
        shutil.rmtree(profile_dir, ignore_errors=True)


def run_desktop_qt(registry: DocumentRegistry, dialogs: DialogCallbacks, url: str) -> int:
    from PySide6.QtCore import QEvent, QObject, QUrl, Qt, Signal, Slot
    from PySide6.QtGui import QColor
    from PySide6.QtWebEngineWidgets import QWebEngineView
    from PySide6.QtWidgets import QApplication, QFileDialog, QMainWindow

    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("WordDiff - Lướt & So sánh Word Khóa Dòng")

    win = QMainWindow()
    win.setWindowTitle("WordDiff — Lướt & So sánh Word Khóa Dòng")
    win.resize(1420, 880)

    view = QWebEngineView(win)
    view.setAcceptDrops(True)
    win.setCentralWidget(view)

    class QtDialogProxy(QObject):
        req_files = Signal(object, object)
        req_folder = Signal(object, object)
        req_save = Signal(str, object, object)
        notify_drop = Signal(list)

        def __init__(self) -> None:
            super().__init__()
            self.req_files.connect(self._on_pick_files, Qt.QueuedConnection)
            self.req_folder.connect(self._on_pick_folder, Qt.QueuedConnection)
            self.req_save.connect(self._on_save_html, Qt.QueuedConnection)
            self.notify_drop.connect(self._on_notify_drop, Qt.QueuedConnection)

        @Slot(object, object)
        def _on_pick_files(self, box: list, ev: threading.Event) -> None:
            try:
                start = dialogs.last_dir if os.path.isdir(dialogs.last_dir) else str(Path.home())
                files, _ = QFileDialog.getOpenFileNames(
                    win, "Chọn các file Word (.docx)", start, "Word Documents (*.docx *.docm);;All Files (*.*)"
                )
                if files:
                    dialogs.last_dir = str(Path(files[0]).parent)
                box.append(files)
            finally:
                ev.set()

        @Slot(object, object)
        def _on_pick_folder(self, box: list, ev: threading.Event) -> None:
            try:
                start = dialogs.last_dir if os.path.isdir(dialogs.last_dir) else str(Path.home())
                folder = QFileDialog.getExistingDirectory(win, "Chọn thư mục chứa file Word (.docx)", start)
                if folder:
                    dialogs.last_dir = folder
                box.append(folder)
            finally:
                ev.set()

        @Slot(str, object, object)
        def _on_save_html(self, default_name: str, box: list, ev: threading.Event) -> None:
            try:
                start = dialogs.last_dir if os.path.isdir(dialogs.last_dir) else str(Path.home())
                out, _ = QFileDialog.getSaveFileName(
                    win, "Lưu báo cáo so sánh Word (HTML)", str(Path(start) / default_name), "HTML Report (*.html)"
                )
                box.append(out)
            finally:
                ev.set()

        @Slot(list)
        def _on_notify_drop(self, paths: list[str]) -> None:
            registry.add_paths(paths)
            view.page().runJavaScript("window.onNativeDropComplete && window.onNativeDropComplete();")

    proxy = QtDialogProxy()

    def _call(sig, *args):
        box: list = []
        ev = threading.Event()
        sig.emit(*args, box, ev)
        ev.wait()
        return box[0] if box else None

    dialogs.pick_files = lambda: _call(proxy.req_files) or []
    dialogs.pick_folder = lambda: _call(proxy.req_folder) or ""
    dialogs.save_html = lambda name: _call(proxy.req_save, name) or ""

    class NativeDropFilter(QObject):
        def eventFilter(self, watched: QObject, event: QEvent) -> bool:
            etype = event.type()
            if etype in (QEvent.DragEnter, QEvent.DragMove):
                md = event.mimeData()  # type: ignore[attr-defined]
                if md and md.hasUrls():
                    local_paths = [u.toLocalFile() for u in md.urls() if u.isLocalFile()]
                    if any(os.path.isdir(p) or p.lower().endswith((".docx", ".docm")) for p in local_paths):
                        event.acceptProposedAction()  # type: ignore[attr-defined]
                        return True
            elif etype == QEvent.Drop:
                md = event.mimeData()  # type: ignore[attr-defined]
                if md and md.hasUrls():
                    local_paths = [u.toLocalFile() for u in md.urls() if u.isLocalFile()]
                    valid = [p for p in local_paths if os.path.isdir(p) or p.lower().endswith((".docx", ".docm"))]
                    if valid:
                        event.acceptProposedAction()  # type: ignore[attr-defined]
                        proxy.notify_drop.emit(valid)
                        return True
            return False

    drop_filter = NativeDropFilter()
    app.installEventFilter(drop_filter)

    view.page().setBackgroundColor(QColor("#f4f6f9"))
    view.setUrl(QUrl(url))
    win.show()
    return app.exec()


def main() -> int:
    _enable_dpi_awareness()
    parser = argparse.ArgumentParser(description="WordDiff — Lướt xem nhanh & So sánh Word Khóa Dòng")
    parser.add_argument("paths", nargs="*", help="Đường dẫn file .docx hoặc thư mục nạp sẵn khi mở")
    parser.add_argument("--port", type=int, default=0, help="Cổng HTTP cục bộ (mặc định tự chọn cổng trống)")
    parser.add_argument("--web", action="store_true", help="Mở bằng trình duyệt mặc định (giữ server chạy)")
    parser.add_argument("--qt", action="store_true", help="Mở bằng cửa sổ PySide6 QtWebEngine (dev)")
    parser.add_argument("--self-check", action="store_true", help="Kiểm tra nội bộ và thoát (dùng cho test EXE)")
    args = parser.parse_args()

    registry = DocumentRegistry()
    if args.paths:
        registry.add_paths(args.paths)

    if args.self_check:
        assert (STATIC_DIR / "index.html").is_file(), f"Missing static assets at {STATIC_DIR}"
        assert (STATIC_DIR / "app.js").is_file()
        assert (STATIC_DIR / "styles.css").is_file()
        print(f"WORDDIFF_SELF_CHECK_OK static={STATIC_DIR} files={len(registry.list_files())}")
        return 0

    dialogs = DialogCallbacks()
    lifecycle = LifecycleState()
    server = create_server(
        registry,
        dialogs,
        host="127.0.0.1",
        port=args.port,
        is_desktop=True,
        lifecycle=lifecycle,
    )
    actual_port = server.server_address[1]
    url = f"http://127.0.0.1:{actual_port}"

    srv_thread = threading.Thread(target=server.serve_forever, daemon=True)
    srv_thread.start()

    try:
        if args.web:
            print(f"[WordDiff] Đang chạy tại {url} (Ctrl+C để thoát)")
            webbrowser.open(url)
            srv_thread.join()
            return 0
        if args.qt:
            return run_desktop_qt(registry, dialogs, url)
        return run_portable_app_window(url, lifecycle)
    except KeyboardInterrupt:
        return 0
    finally:
        server.shutdown()
        server.server_close()


if __name__ == "__main__":
    raise SystemExit(main())
