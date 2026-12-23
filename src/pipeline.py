from collections.abc import Callable, Sequence
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path
import re
import threading
import time

from src.auditor import build_audit_report
from src.exporter import DEFAULT_BRAND, BrandConfig, export_docx
from src.extractor import extract_pages
from src.llm_client import LLMClientError, LocalLLMClient
from src.models import AuditReport, AuditWarning, PageInput, Transaction


class PipelineError(RuntimeError):
    """Raised when no input statements can be processed."""


class PipelineCancelled(RuntimeError):
    """Raised when the user cancels a running batch."""


@dataclass(frozen=True, kw_only=True)
class ProgressEvent:
    stage: str  # "extracting" | "analyzing" | "auditing" | "exporting" | "done"
    message: str
    percent: int  # 0..100
    file_index: int = 0
    total_files: int = 0
    file_name: str = ""
    page_number: int = 0
    total_pages: int = 0
    mode: str = ""
    elapsed_s: float = 0.0


@dataclass(frozen=True, kw_only=True)
class PipelineResult:
    report: AuditReport
    output_path: Path
    elapsed_s: float
    text_pages: int
    image_pages: int


ProgressCallback = Callable[[ProgressEvent], None]


def build_default_output_path(
    client_name: str | None = None,
    base_dir: Path | None = None,
) -> Path:
    target_dir = base_dir or (Path.home() / "Documents" / "DSG Explanations")
    target_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    if client_name and client_name.strip():
        slug = re.sub(r"[^A-Za-z0-9]+", "_", client_name.strip()).strip("_")[:40]
        stem = (
            f"DSG_Explanations_{slug}_{timestamp}"
            if slug
            else f"DSG_Explanations_{timestamp}"
        )
    else:
        stem = f"DSG_Explanations_{timestamp}"

    candidate = target_dir / f"{stem}.docx"
    counter = 2
    while candidate.exists():
        candidate = target_dir / f"{stem}_{counter}.docx"
        counter += 1
    return candidate


def run_pipeline(
    file_paths: Sequence[Path],
    *,
    output_path: Path | None = None,
    client_name: str | None = None,
    threshold: Decimal = Decimal("500.00"),
    base_url: str = "http://127.0.0.1:8081",
    dpi: int = 180,
    brand: BrandConfig = DEFAULT_BRAND,
    on_progress: ProgressCallback | None = None,
    cancel_event: threading.Event | None = None,
) -> PipelineResult:
    if not file_paths:
        raise PipelineError("Please add at least one bank statement PDF or image.")

    start_time = time.monotonic()

    def emit(
        stage: str,
        message: str,
        percent: int,
        *,
        file_index: int = 0,
        file_name: str = "",
        page_number: int = 0,
        total_pages: int = 0,
        mode: str = "",
    ) -> None:
        if on_progress is not None:
            on_progress(
                ProgressEvent(
                    stage=stage,
                    message=message,
                    percent=max(0, min(100, percent)),
                    file_index=file_index,
                    total_files=len(file_paths),
                    file_name=file_name,
                    page_number=page_number,
                    total_pages=total_pages,
                    mode=mode,
                    elapsed_s=time.monotonic() - start_time,
                )
            )

    def check_cancelled() -> None:
        if cancel_event is not None and cancel_event.is_set():
            raise PipelineCancelled("Processing cancelled.")

    # Phase 1: Extract pages upfront so total_pages is exact for progress reporting
    source_files: list[str] = []
    extra_warnings: list[AuditWarning] = []
    queued_pages: list[
        tuple[int, int, int, PageInput]
    ] = []  # (file_idx, file_page_total, page_num, page)

    total_files = len(file_paths)
    for file_idx, file_path in enumerate(file_paths, start=1):
        check_cancelled()
        prep_pct = int((file_idx - 1) / total_files * 10)
        emit(
            "extracting",
            f"Reading {file_path.name} ({file_idx}/{total_files})...",
            prep_pct,
            file_index=file_idx,
            file_name=file_path.name,
        )
        try:
            pages = extract_pages(file_path, dpi=dpi)
        except (FileNotFoundError, ValueError, OSError) as exc:
            extra_warnings.append(
                AuditWarning(
                    source_file=file_path.name,
                    page_number=1,
                    reason=f"Could not read file: {exc}",
                )
            )
            continue

        source_files.append(file_path.name)
        for page in pages:
            queued_pages.append((file_idx, len(pages), page.page_number, page))

    if not source_files:
        detail = (
            extra_warnings[0].reason if extra_warnings else "No readable files found."
        )
        raise PipelineError(detail)

    # Phase 2: Analyze each page with the local LLM
    client = LocalLLMClient(base_url=base_url)
    all_transactions: list[Transaction] = []
    total_pages_all = len(queued_pages)
    text_pages = 0
    image_pages = 0

    for idx, (file_idx, file_page_total, page_num, page) in enumerate(
        queued_pages, start=1
    ):
        check_cancelled()
        if page.mode == "text":
            text_pages += 1
            mode_label = "digital text"
        else:
            image_pages += 1
            mode_label = "scanned image"

        pct = 10 + int(((idx - 1) / max(1, total_pages_all)) * 82)
        emit(
            "analyzing",
            f"{page.source_file} — page {page_num} of {file_page_total} ({mode_label})",
            pct,
            file_index=file_idx,
            file_name=page.source_file,
            page_number=page_num,
            total_pages=total_pages_all,
            mode=page.mode,
        )

        try:
            txs = client.extract_page(page)
        except LLMClientError as exc:
            extra_warnings.append(
                AuditWarning(
                    source_file=page.source_file,
                    page_number=page_num,
                    reason=f"Extraction failed on this page: {exc}",
                )
            )
            continue

        all_transactions.extend(txs)

    check_cancelled()

    # Phase 3: Deterministic balance reconciliation & Word document export
    emit("auditing", "Reconciling running balances...", 94)
    report = build_audit_report(
        source_files=source_files,
        transactions=all_transactions,
        threshold=threshold,
        extra_warnings=extra_warnings,
    )

    final_output = output_path or build_default_output_path(client_name=client_name)
    emit("exporting", "Building branded Word document...", 98)
    saved_path = export_docx(report, final_output, client_name=client_name, brand=brand)

    elapsed_s = time.monotonic() - start_time
    emit("done", "Finished.", 100)

    return PipelineResult(
        report=report,
        output_path=saved_path,
        elapsed_s=elapsed_s,
        text_pages=text_pages,
        image_pages=image_pages,
    )
