import argparse
import atexit
import base64
from decimal import Decimal, InvalidOperation
import json
import os
from pathlib import Path
import platform
import subprocess
import threading
from typing import Any

import webview
from webview.dom import DOMEventHandler

from src.extractor import SUPPORTED_IMAGE_SUFFIXES
from src.pipeline import PipelineCancelled, PipelineError, ProgressEvent, run_pipeline
from src.server import PROJECT_ROOT, LlamaServerManager, ServerConfig, ServerError

ALLOWED_SUFFIXES = {".pdf"} | SUPPORTED_IMAGE_SUFFIXES
UI_HTML_PATH = Path(__file__).resolve().parent / "ui" / "index.html"
LOGO_PATH = PROJECT_ROOT / "assets" / "dsg_logo.png"


def _format_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.0f} KB"
    return f"{num_bytes / (1024 * 1024):.1f} MB"


def _describe_paths(raw_paths: list[str]) -> list[dict[str, str]]:
    items: list[dict[str, str]] = []
    for raw in raw_paths:
        p = Path(raw)
        if not p.is_file():
            continue
        ext = p.suffix.lower()
        if ext not in ALLOWED_SUFFIXES:
            continue
        items.append(
            {
                "path": str(p.resolve()),
                "name": p.name,
                "ext": ext,
                "size_label": _format_size(p.stat().st_size),
            }
        )
    return items


def _load_html() -> str:
    html = UI_HTML_PATH.read_text(encoding="utf-8")
    if LOGO_PATH.is_file():
        encoded = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
        logo_html = (
            f'<img src="data:image/png;base64,{encoded}" alt="DSG Home Finance" />'
        )
    else:
        logo_html = '<span class="brand-wordmark">dsg</span>'
    return html.replace("__LOGO_HTML__", logo_html)


def _open_path_with_os(target: Path) -> None:
    system = platform.system()
    if system == "Windows":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif system == "Darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


class AppController:
    def __init__(self, server_config: ServerConfig) -> None:
        self._server = LlamaServerManager(server_config)
        self._window: webview.Window | None = None
        self._lock = threading.Lock()
        self._cancel_event = threading.Event()
        self._worker: threading.Thread | None = None
        self._server_status = "loading"
        self._server_detail = "Starting AI engine..."
        self._allowed_outputs: set[Path] = set()

    def attach_window(self, window: webview.Window) -> None:
        self._window = window
        window.events.closed += self.shutdown

    def on_window_ready(self) -> None:
        self._bind_drop_events()
        threading.Thread(target=self._boot_server, daemon=True).start()

    def get_initial_state(self) -> dict[str, str]:
        with self._lock:
            return {
                "server_status": self._server_status,
                "server_detail": self._server_detail,
            }

    def pick_files(self) -> list[dict[str, str]]:
        if self._window is None:
            return []
        dialog_type = (
            webview.FileDialog.OPEN
            if hasattr(webview, "FileDialog")
            else webview.OPEN_DIALOG
        )
        selected = self._window.create_file_dialog(
            dialog_type,
            allow_multiple=True,
            file_types=(
                "Bank Statements (*.pdf;*.png;*.jpg;*.jpeg;*.webp)",
                "All files (*.*)",
            ),
        )
        if not selected:
            return []
        return _describe_paths(list(selected))

    def start_run(
        self,
        raw_paths: list[str],
        client_name: str,
        threshold_str: str,
    ) -> dict[str, Any]:
        with self._lock:
            if self._worker is not None and self._worker.is_alive():
                return {"ok": False, "error": "A batch is already running."}
            if self._server_status != "ready":
                return {"ok": False, "error": "The AI engine is not ready yet."}

        try:
            threshold = Decimal(str(threshold_str).strip() or "500.00")
            if threshold < Decimal("0"):
                raise InvalidOperation
        except InvalidOperation:
            return {
                "ok": False,
                "error": "Please enter a valid positive threshold amount.",
            }

        paths = [Path(p) for p in raw_paths if Path(p).is_file()]
        if not paths:
            return {"ok": False, "error": "No valid statement files were selected."}

        self._cancel_event.clear()
        worker = threading.Thread(
            target=self._run_worker,
            args=(paths, client_name.strip() or None, threshold),
            daemon=True,
        )
        with self._lock:
            self._worker = worker
        worker.start()
        return {"ok": True}

    def cancel_run(self) -> None:
        self._cancel_event.set()

    def open_document(self, path_str: str) -> None:
        target = Path(path_str).resolve()
        if target in self._allowed_outputs and target.is_file():
            _open_path_with_os(target)

    def open_output_folder(self, path_str: str) -> None:
        target = Path(path_str).resolve()
        if target in self._allowed_outputs and target.parent.is_dir():
            _open_path_with_os(target.parent)

    def shutdown(self) -> None:
        self._cancel_event.set()
        self._server.stop()

    def _boot_server(self) -> None:
        try:
            mode = self._server.start()
            detail = (
                "AI Engine Ready (Offline)"
                if mode == "started"
                else "Connected to Local Server"
            )
            with self._lock:
                self._server_status = "ready"
                self._server_detail = detail
            self._emit({"type": "server_status", "status": "ready", "detail": detail})
        except ServerError as exc:
            with self._lock:
                self._server_status = "error"
                self._server_detail = str(exc)
            self._emit({"type": "server_status", "status": "error", "detail": str(exc)})

    def _run_worker(
        self,
        paths: list[Path],
        client_name: str | None,
        threshold: Decimal,
    ) -> None:
        def on_progress(ev: ProgressEvent) -> None:
            self._emit(
                {
                    "type": "progress",
                    "message": ev.message,
                    "percent": ev.percent,
                    "elapsed_s": f"{ev.elapsed_s:.0f}",
                }
            )

        try:
            result = run_pipeline(
                paths,
                client_name=client_name,
                threshold=threshold,
                base_url=self._server.base_url,
                on_progress=on_progress,
                cancel_event=self._cancel_event,
            )
        except PipelineCancelled:
            self._emit({"type": "cancelled"})
            return
        except (PipelineError, Exception) as exc:
            self._emit({"type": "error", "message": str(exc)})
            return

        resolved_out = result.output_path.resolve()
        self._allowed_outputs.add(resolved_out)

        flagged = result.report.flagged_transactions
        total_in = sum(
            (t.amount for t in flagged if t.direction == "IN"), Decimal("0.00")
        )
        total_out = sum(
            (t.amount for t in flagged if t.direction == "OUT"), Decimal("0.00")
        )

        self._emit(
            {
                "type": "complete",
                "output_path": str(resolved_out),
                "total_rows": len(result.report.all_transactions),
                "flagged_count": len(flagged),
                "flagged_in": f"{total_in:,.2f}",
                "flagged_out": f"{total_out:,.2f}",
                "text_pages": result.text_pages,
                "image_pages": result.image_pages,
                "elapsed_s": f"{result.elapsed_s:.1f}",
                "warnings": [
                    {
                        "source_file": w.source_file,
                        "page_number": w.page_number,
                        "reason": w.reason,
                    }
                    for w in result.report.warnings
                ],
            }
        )

    def _bind_drop_events(self) -> None:
        if self._window is None:
            return
        try:
            doc = self._window.dom.document
            doc.events.dragover += DOMEventHandler(
                lambda _e: None, prevent_default=True, stop_propagation=False
            )
            doc.events.drop += DOMEventHandler(
                self._on_drop, prevent_default=True, stop_propagation=False
            )
        except Exception:
            # Some Linux WebKitGTK builds don't expose pywebview DOM drop events;
            # Browse Files still handles selection cleanly.
            pass

    def _on_drop(self, event: dict[str, Any]) -> None:
        files = event.get("dataTransfer", {}).get("files", [])
        if not files:
            return

        raw_paths = [
            f["pywebviewFullPath"] for f in files if f.get("pywebviewFullPath")
        ]
        if not raw_paths:
            self._emit(
                {
                    "type": "toast",
                    "message": "Drag-and-drop path access is unavailable on this desktop backend — please click 'Browse Files'.",
                }
            )
            return

        described = _describe_paths(raw_paths)
        if not described:
            self._emit(
                {
                    "type": "toast",
                    "message": "Unsupported file type. Drop PDF or image files (.pdf, .png, .jpg, .webp).",
                }
            )
            return

        self._emit({"type": "files_dropped", "files": described})

    def _emit(self, payload: dict[str, Any]) -> None:
        if self._window is None:
            return
        try:
            self._window.evaluate_js(f"window.__onAppEvent({json.dumps(payload)})")
        except Exception:
            pass


class AppAPI:
    """Thin public facade exposed to window.pywebview.api."""

    def __init__(self, controller: AppController) -> None:
        self._controller = controller

    def get_initial_state(self) -> dict[str, str]:
        return self._controller.get_initial_state()

    def pick_files(self) -> list[dict[str, str]]:
        return self._controller.pick_files()

    def start_run(
        self,
        raw_paths: list[str],
        client_name: str,
        threshold_str: str,
    ) -> dict[str, Any]:
        return self._controller.start_run(raw_paths, client_name, threshold_str)

    def cancel_run(self) -> None:
        self._controller.cancel_run()

    def open_document(self, path_str: str) -> None:
        self._controller.open_document(path_str)

    def open_output_folder(self, path_str: str) -> None:
        self._controller.open_output_folder(path_str)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="DSG Home Finance Statement Tool")
    parser.add_argument("--port", type=int, default=8081)
    parser.add_argument("--context-size", type=int, default=8192)
    parser.add_argument(
        "--no-mmproj-offload",
        action="store_true",
        help="Run the vision projector on CPU (workaround for Vulkan iGPU issues).",
    )
    parser.add_argument("--debug", action="store_true", help="Open WebView DevTools.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    config = ServerConfig(
        port=args.port,
        context_size=args.context_size,
        mmproj_offload=not args.no_mmproj_offload,
    )
    controller = AppController(config)
    atexit.register(controller.shutdown)

    window = webview.create_window(
        "DSG Home Finance — Statement Tool",
        html=_load_html(),
        js_api=AppAPI(controller),
        width=960,
        height=760,
        min_size=(820, 620),
    )
    controller.attach_window(window)
    webview.start(controller.on_window_ready, debug=args.debug)


if __name__ == "__main__":
    main()
