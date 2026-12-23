import argparse
from decimal import Decimal
from pathlib import Path
import sys
import time
import urllib.error
import urllib.request

from src.auditor import build_audit_report
from src.exporter import export_docx
from src.extractor import extract_pages
from src.llm_client import LLMClientError, LocalLLMClient
from src.models import AuditWarning, Transaction


def _check_server_health(base_url: str) -> None:
    health_url = f"{base_url.rstrip('/')}/health"
    try:
        with urllib.request.urlopen(health_url, timeout=3) as resp:
            if resp.status == 200:
                return
    except urllib.error.URLError, TimeoutError, OSError:
        pass

    print(
        f"Error: Could not reach llama-server at {base_url}.\n"
        "Start it in another terminal first, e.g.:\n"
        "  llama-server -m bin/model/Qwen3.5-9B-UD-Q4_K_XL.gguf "
        "--mmproj bin/model/mmproj-BF16.gguf --host 127.0.0.1 --port 8081 "
        "-ngl 99 -c 8192 --reasoning off",
        file=sys.stderr,
    )
    sys.exit(1)


def _print_transactions(
    transactions: list[Transaction],
    threshold: Decimal,
    flagged_only: bool,
) -> None:
    rows = (
        [tx for tx in transactions if tx.amount >= threshold]
        if flagged_only
        else transactions
    )
    if not rows:
        print("\nNo matching transactions found.")
        return

    header = (
        f"{'Flag':<4} | {'Pg':>2} | {'Date':<10} | {'Dir':<3} | "
        f"{'Amount':>10} | {'Balance':>11} | {'From / To':<26} | {'Details'}"
    )
    print("\n" + header)
    print("-" * len(header))

    for tx in rows:
        flag = ">>>" if tx.amount >= threshold else ""
        amount_str = f"£{tx.amount:,.2f}"
        bal_str = f"£{tx.balance:,.2f}" if tx.balance is not None else "-"
        counterparty = (
            (tx.counterparty[:23] + "...")
            if len(tx.counterparty) > 26
            else tx.counterparty
        )
        desc = (
            (tx.description[:47] + "...")
            if len(tx.description) > 50
            else tx.description
        )

        print(
            f"{flag:<4} | {tx.page_number:>2} | {tx.date:<10} | {tx.direction:<3} | "
            f"{amount_str:>10} | {bal_str:>11} | {counterparty:<26} | {desc}"
        )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract, audit, and export UK bank statement transactions to .docx."
    )
    parser.add_argument(
        "files",
        nargs="+",
        type=Path,
        help="One or more PDF or image bank statements to process.",
    )
    parser.add_argument(
        "--url",
        default="http://127.0.0.1:8081",
        help="Base URL of the local llama-server (default: http://127.0.0.1:8081).",
    )
    parser.add_argument(
        "--threshold",
        type=Decimal,
        default=Decimal("500.00"),
        help="Amount threshold in GBP to flag (default: 500.00).",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=180,
        help="Render DPI for scanned PDF pages (default: 180).",
    )
    parser.add_argument(
        "--flagged-only",
        action="store_true",
        help="Only print transactions at or above the threshold.",
    )
    parser.add_argument(
        "--client",
        default=None,
        help="Optional client name to include in the Word document header.",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=Path("output/statement_explanations.docx"),
        help="Output .docx path (default: output/statement_explanations.docx).",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    _check_server_health(args.url)

    client = LocalLLMClient(base_url=args.url)
    source_files: list[str] = []
    all_transactions: list[Transaction] = []
    extra_warnings: list[AuditWarning] = []
    total_start = time.perf_counter()
    text_pages = 0
    image_pages = 0

    for file_path in args.files:
        print(f"\n=== Extracting: {file_path} ===")
        try:
            pages = extract_pages(file_path, dpi=args.dpi)
        except (FileNotFoundError, ValueError) as exc:
            print(f"Skipping {file_path}: {exc}", file=sys.stderr)
            continue

        source_files.append(file_path.name)
        file_transactions: list[Transaction] = []

        for page in pages:
            if page.mode == "text":
                text_pages += 1
            else:
                image_pages += 1

            t0 = time.perf_counter()
            print(
                f"  Page {page.page_number}/{len(pages)} [{page.mode}] ... ",
                end="",
                flush=True,
            )
            try:
                txs = client.extract_page(page)
            except LLMClientError as exc:
                print(f"FAILED ({exc})")
                extra_warnings.append(
                    AuditWarning(
                        source_file=page.source_file,
                        page_number=page.page_number,
                        reason=f"Page extraction failed: {exc}",
                    )
                )
                continue

            elapsed = time.perf_counter() - t0
            print(f"{len(txs)} rows ({elapsed:.1f}s)")
            file_transactions.extend(txs)

        _print_transactions(file_transactions, args.threshold, args.flagged_only)
        all_transactions.extend(file_transactions)

    report = build_audit_report(
        source_files=source_files,
        transactions=all_transactions,
        threshold=args.threshold,
        extra_warnings=extra_warnings,
    )
    saved_path = export_docx(report, args.out, client_name=args.client)
    total_elapsed = time.perf_counter() - total_start

    print("\n=== Audit Warnings ===")
    if not report.warnings:
        print("None — all running balances reconciled cleanly.")
    else:
        for w in report.warnings:
            print(f"  [!] {w.source_file} (p.{w.page_number}): {w.reason}")

    print("\n=== Summary ===")
    print(
        f"Pages processed : {text_pages + image_pages} ({text_pages} text, {image_pages} image/vision)"
    )
    print(f"Total rows      : {len(report.all_transactions)}")
    print(f"Flagged (>=£{report.threshold:,.2f}): {len(report.flagged_transactions)}")
    print(f"Audit warnings  : {len(report.warnings)}")
    print(f"Word doc saved  : {saved_path.resolve()}")
    print(f"Total time      : {total_elapsed:.1f}s")


if __name__ == "__main__":
    main()
