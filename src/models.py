from dataclasses import dataclass
from decimal import Decimal
from typing import Literal

from pydantic import BaseModel, Field

Direction = Literal["IN", "OUT"]
PageMode = Literal["text", "image"]


# --- Untrusted LLM Boundary (JSON Schema for llama-server) ---


class RawTransaction(BaseModel):
    date: str = Field(
        description="Transaction date normalized to YYYY-MM-DD if year is visible, otherwise exactly as printed."
    )
    counterparty: str = Field(
        description=(
            "The external sender (if IN) or recipient/merchant/account (if OUT), "
            "including any external account name or sort code/digits shown "
            "(e.g. 'J Smith', 'HMRC', 'Barclaycard ****4321', 'Vanguard'). "
            "Use 'Unknown' only if no sender or recipient is printed."
        )
    )
    description: str = Field(
        description=(
            "Remaining transaction details, payment type, or reference on a single line "
            "(e.g. 'Faster Payment - Ref: Car Deposit', 'Direct Debit', 'Card Payment')."
        )
    )
    direction: Direction = Field(
        description="IN for money in / credits / deposits; OUT for money out / debits / payments."
    )
    amount: str = Field(
        description="Positive numeric transaction amount only (e.g. '1250.00'), with no currency symbols or commas."
    )
    balance: str | None = Field(
        default=None,
        description=(
            "Running account balance immediately after this transaction if printed on the row "
            "(include leading '-' if overdrawn / DR), otherwise null."
        ),
    )


class PageExtractionResult(BaseModel):
    transactions: list[RawTransaction] = Field(
        default_factory=list,
        description="All transactions on the page in the order they appear. Empty list if none exist.",
    )


# --- Trusted Internal Domain Models ---


@dataclass(frozen=True, kw_only=True)
class PageInput:
    source_file: str
    page_number: int
    mode: PageMode
    content: str  # Layout-preserved text when mode == "text"; base64 image string when mode == "image"
    mime_type: str | None = (
        None  # e.g. "image/png" or "image/jpeg" when mode == "image"
    )


@dataclass(frozen=True, kw_only=True)
class Transaction:
    date: str
    counterparty: str
    description: str
    direction: Direction
    amount: Decimal
    balance: Decimal | None = None
    source_file: str
    page_number: int


@dataclass(frozen=True, kw_only=True)
class AuditWarning:
    source_file: str
    page_number: int
    reason: str


@dataclass(frozen=True, kw_only=True)
class AuditReport:
    source_files: tuple[str, ...]
    threshold: Decimal
    all_transactions: tuple[Transaction, ...]
    flagged_transactions: tuple[Transaction, ...]
    warnings: tuple[AuditWarning, ...]
