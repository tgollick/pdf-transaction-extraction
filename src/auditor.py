from collections import defaultdict
from collections.abc import Sequence
from decimal import Decimal

from src.models import AuditReport, AuditWarning, Transaction


def build_audit_report(
    source_files: Sequence[str],
    transactions: Sequence[Transaction],
    threshold: Decimal = Decimal("500.00"),
    extra_warnings: Sequence[AuditWarning] = (),
) -> AuditReport:
    warnings: list[AuditWarning] = list(extra_warnings)

    grouped: dict[str, list[Transaction]] = defaultdict(list)
    for tx in transactions:
        grouped[tx.source_file].append(tx)

    for source_file in source_files:
        file_txs = grouped.get(source_file, [])
        if not file_txs:
            warnings.append(
                AuditWarning(
                    source_file=source_file,
                    page_number=1,
                    reason="No transactions were extracted from this file. Please check manually.",
                )
            )
            continue

        warnings.extend(_reconcile_file_balances(source_file, file_txs))

    flagged = tuple(tx for tx in transactions if tx.amount >= threshold)

    return AuditReport(
        source_files=tuple(source_files),
        threshold=threshold,
        all_transactions=tuple(transactions),
        flagged_transactions=flagged,
        warnings=tuple(warnings),
    )


def _signed_delta(tx: Transaction) -> Decimal:
    return tx.amount if tx.direction == "IN" else -tx.amount


def _reconcile_file_balances(
    source_file: str,
    txs: list[Transaction],
) -> list[AuditWarning]:
    balanced_indices = [i for i, tx in enumerate(txs) if tx.balance is not None]
    if len(balanced_indices) < 2:
        return []

    # Auto-detect whether this bank orders rows oldest-first or newest-first
    fwd_matches = 0
    rev_matches = 0
    for a, b in zip(balanced_indices, balanced_indices[1:]):
        bal_a = txs[a].balance
        bal_b = txs[b].balance
        if bal_a is None or bal_b is None:
            continue

        fwd_delta = sum(
            (_signed_delta(txs[k]) for k in range(a + 1, b + 1)), Decimal("0")
        )
        if bal_a + fwd_delta == bal_b:
            fwd_matches += 1

        rev_delta = sum((_signed_delta(txs[k]) for k in range(a, b)), Decimal("0"))
        if bal_b + rev_delta == bal_a:
            rev_matches += 1

    is_reverse = rev_matches > fwd_matches
    warnings: list[AuditWarning] = []

    for a, b in zip(balanced_indices, balanced_indices[1:]):
        bal_a = txs[a].balance
        bal_b = txs[b].balance
        if bal_a is None or bal_b is None:
            continue

        if not is_reverse:
            delta = sum(
                (_signed_delta(txs[k]) for k in range(a + 1, b + 1)), Decimal("0")
            )
            expected = bal_a + delta
            actual = bal_b
            suspect = txs[b]
        else:
            delta = sum((_signed_delta(txs[k]) for k in range(a, b)), Decimal("0"))
            expected = bal_b + delta
            actual = bal_a
            suspect = txs[a]

        if expected != actual:
            diff = actual - expected
            warnings.append(
                AuditWarning(
                    source_file=source_file,
                    page_number=suspect.page_number,
                    reason=(
                        f"Balance mismatch near {suspect.date} ({suspect.counterparty}): "
                        f"expected £{expected:,.2f}, found £{actual:,.2f} "
                        f"(difference £{diff:+,.2f}). A row may be misread or missing."
                    ),
                )
            )

    return warnings
