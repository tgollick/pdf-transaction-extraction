from dataclasses import dataclass
from pathlib import Path
import platform
import shutil
import subprocess
import threading
import time
from typing import IO, Literal
import urllib.error
import urllib.request

ServerStartStatus = Literal["started", "attached"]

PROJECT_ROOT = Path(__file__).resolve().parent.parent


class ServerError(RuntimeError):
    """Raised when llama-server cannot be located, started, or reaches a bad state."""


@dataclass(frozen=True, kw_only=True)
class ServerConfig:
    host: str = "127.0.0.1"
    port: int = 8081
    binary_path: Path | None = None
    model_path: Path | None = None
    mmproj_path: Path | None = None
    n_gpu_layers: int = 99
    context_size: int = 8192
    mmproj_offload: bool = True  # Set False if a GPU/driver needs CPU vision encoding
    startup_timeout_s: float = 120.0
    log_path: Path = PROJECT_ROOT / "logs" / "llama_server.log"

    @property
    def base_url(self) -> str:
        return f"http://{self.host}:{self.port}"


class LlamaServerManager:
    """Manages a local llama-server process (or attaches cleanly to an existing one)."""

    def __init__(self, config: ServerConfig = ServerConfig()) -> None:
        self.config = config
        self._lock = threading.Lock()
        self._stop_event = threading.Event()
        self._proc: subprocess.Popen[bytes] | None = None
        self._log_file: IO[bytes] | None = None
        self._attached_existing = False

    @property
    def base_url(self) -> str:
        return self.config.base_url

    def is_healthy(self, timeout_s: float = 2.0) -> bool:
        health_url = f"{self.config.base_url}/health"
        try:
            with urllib.request.urlopen(health_url, timeout=timeout_s) as resp:
                return resp.status == 200
        except urllib.error.URLError, TimeoutError, OSError:
            return False

    def start(self) -> ServerStartStatus:
        self._stop_event.clear()

        if self.is_healthy():
            with self._lock:
                self._attached_existing = True
            return "attached"

        binary = _resolve_binary(self.config.binary_path)
        model_path = _resolve_model(self.config.model_path)
        mmproj_path = _resolve_mmproj(self.config.mmproj_path)

        cmd = [
            str(binary),
            "-m",
            str(model_path),
            "--mmproj",
            str(mmproj_path),
            "--host",
            self.config.host,
            "--port",
            str(self.config.port),
            "-ngl",
            str(self.config.n_gpu_layers),
            "-c",
            str(self.config.context_size),
            "--reasoning",
            "off",
        ]
        if not self.config.mmproj_offload:
            cmd.append("--no-mmproj-offload")

        creationflags = (
            getattr(subprocess, "CREATE_NO_WINDOW", 0)
            if platform.system() == "Windows"
            else 0
        )

        self.config.log_path.parent.mkdir(parents=True, exist_ok=True)
        with self._lock:
            if self._stop_event.is_set():
                raise ServerError("Server startup cancelled.")

            log_file = open(self.config.log_path, "wb")
            try:
                proc = subprocess.Popen(
                    cmd,
                    stdout=log_file,
                    stderr=subprocess.STDOUT,
                    stdin=subprocess.DEVNULL,
                    cwd=str(PROJECT_ROOT),
                    creationflags=creationflags,
                )
            except OSError as exc:
                log_file.close()
                raise ServerError(
                    f"Failed to launch llama-server ({binary}): {exc}"
                ) from exc

            self._log_file = log_file
            self._proc = proc
            self._attached_existing = False

        deadline = time.monotonic() + self.config.startup_timeout_s
        while time.monotonic() < deadline:
            if self._stop_event.is_set():
                self.stop()
                raise ServerError("Server startup cancelled.")

            rc = proc.poll()
            if rc is not None:
                tail = _read_log_tail(self.config.log_path)
                self.stop()
                raise ServerError(
                    f"llama-server exited early (code {rc})."
                    + (f"\nLast log lines:\n{tail}" if tail else "")
                )

            if self.is_healthy(timeout_s=1.5):
                return "started"

            self._stop_event.wait(timeout=0.5)

        tail = _read_log_tail(self.config.log_path)
        self.stop()
        raise ServerError(
            f"llama-server did not become ready within {self.config.startup_timeout_s:.0f}s."
            + (f"\nCheck {self.config.log_path}:\n{tail}" if tail else "")
        )

    def stop(self) -> None:
        self._stop_event.set()
        with self._lock:
            if self._attached_existing:
                self._attached_existing = False
                return

            proc = self._proc
            log_file = self._log_file
            self._proc = None
            self._log_file = None

        if proc is not None and proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=5.0)
            except subprocess.TimeoutExpired:
                proc.kill()
                try:
                    proc.wait(timeout=3.0)
                except subprocess.TimeoutExpired:
                    pass

        if log_file is not None:
            try:
                log_file.close()
            except OSError:
                pass


def _resolve_binary(explicit: Path | None) -> Path:
    if explicit is not None:
        if explicit.is_file():
            return explicit
        raise ServerError(f"llama-server binary not found at: {explicit}")

    is_windows = platform.system() == "Windows"
    candidates = (
        PROJECT_ROOT
        / "bin"
        / ("windows" if is_windows else "linux")
        / ("llama-server.exe" if is_windows else "llama-server"),
        PROJECT_ROOT / "bin" / ("llama-server.exe" if is_windows else "llama-server"),
    )
    for path in candidates:
        if path.is_file():
            return path

    found_on_path = shutil.which("llama-server")
    if found_on_path:
        return Path(found_on_path)

    raise ServerError(
        "Could not find llama-server. Place it in bin/windows/llama-server.exe "
        "(or bin/linux/llama-server), or ensure it is on PATH."
    )


def _resolve_model(explicit: Path | None) -> Path:
    if explicit is not None:
        if explicit.is_file():
            return explicit
        raise ServerError(f"Model file not found at: {explicit}")

    model_dir = PROJECT_ROOT / "bin" / "model"
    preferred = model_dir / "Qwen3.5-9B-UD-Q4_K_XL.gguf"
    if preferred.is_file():
        return preferred

    if model_dir.is_dir():
        matches = sorted(
            p
            for p in model_dir.glob("*.gguf")
            if not p.name.lower().startswith("mmproj")
        )
        if matches:
            return matches[0]

    raise ServerError(
        f"No language model (.gguf) found in {model_dir}. "
        "Expected Qwen3.5-9B-UD-Q4_K_XL.gguf (or Qwen3.5-9B-Q4_K_M.gguf)."
    )


def _resolve_mmproj(explicit: Path | None) -> Path:
    if explicit is not None:
        if explicit.is_file():
            return explicit
        raise ServerError(f"Vision projector not found at: {explicit}")

    bf16 = PROJECT_ROOT / "bin" / "model" / "mmproj-BF16.gguf"
    if bf16.is_file():
        return bf16

    raise ServerError(
        f"Vision projector not found at {bf16}. "
        "Use mmproj-BF16.gguf (not mmproj-F16.gguf, which overflows on Vulkan)."
    )


def _read_log_tail(log_path: Path, max_lines: int = 15) -> str:
    try:
        lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()
        return "\n".join(lines[-max_lines:])
    except OSError:
        return ""
