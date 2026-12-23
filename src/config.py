import shutil
import sys
from dataclasses import dataclass
from pathlib import Path

_BASE_DIR: Path = Path(__file__).resolve().parent
_THRESHOLD: float = 500.00
_PORT: str = "8080"
_RENDER_DPI: int = 180


@dataclass(frozen=True)
class ProgramConfig:
    base_dir: Path
    bin_dir: Path
    threshold: float
    port: str
    render_dpi: int


def get_bin_path() -> Path:
    if sys.platform == "win32":
        bundled = _BASE_DIR / "bin" / "windows"
        if bundled.exists():
            return bundled
    else:
        bundled = _BASE_DIR / "bin" / "linux"
        if bundled.exists():
            return bundled

    on_path = shutil.which("bin")
    if on_path:
        return Path(on_path)

    raise FileNotFoundError("Could not find llama-server binary.")


def get_config() -> ProgramConfig:
    return ProgramConfig(
        base_dir=_BASE_DIR,
        bin_dir=get_bin_path(),
        threshold=_THRESHOLD,
        port=_PORT,
        render_dpi=_RENDER_DPI,
    )
