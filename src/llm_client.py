from decimal import Decimal, InvalidOperation
import json
import urllib.error
import urllib.request
from typing import Any

from src.models import PageExtractionResult, PageInput, Transaction

TEXT_SYSTEM_PROMPT = """You extract UK bank statement transactions into strict JSON.
Rules:
1. Extract EVERY transaction row on the page in order. Do NOT filter by amount.
2. Use whitespace column alignment to separate Money In / Credits (IN), Money Out / Debits (OUT), and Running Balance.
3. Put the external sender (for IN) or external recipient/merchant/account (for OUT) in `counterparty`.
4. Put remaining payment type/reference details in `description`, merging multi-line descriptions into a single line.
5. Ignore headers, footers, page summaries, and 'Balance brought forward' / 'Balance carried forward' rows.
6. Output `amount` as a positive decimal string (e.g. "540.00") with no currency symbols or commas.
7. Output `balance` as shown on the row (with a leading '-' if overdrawn or marked DR), or null if no balance is printed on that row."""

VISION_SYSTEM_PROMPT = """You extract UK bank statement transactions from a scanned page or photo into strict JSON.
Rules:
1. Extract EVERY visible transaction row on the page in order. Do NOT filter by amount.
2. Pay close attention to visual column headers and alignment to separate Paid In / Money In (IN), Paid Out / Money Out (OUT), and Balance.
3. Put the external sender (for IN) or external recipient/merchant/account (for OUT) in `counterparty`.
4. Put remaining payment type/reference details in `description`, merging wrapped lines into one clean string.
5. Ignore bank headers, legal footers, summary boxes, and 'Balance brought forward' / 'Balance carried forward' rows.
6. Read digits and decimal points carefully. Output `amount` as a positive decimal string (e.g. "540.00") with no currency symbols or commas.
7. Output `balance` with a leading '-' if overdrawn or marked DR/OD, or null if not printed on that row."""


class LLMClientError(RuntimeError):
    """Raised when the local llama-server request fails or returns invalid data."""


class LocalLLMClient:
    """HTTP client for a local llama-server running Qwen3.5-9B + mmproj vision."""

    def __init__(
        self,
        base_url: str = "http://127.0.0.1:8081",
        timeout_s: float = 300.0,
    ) -> None:
        self._endpoint = f"{base_url.rstrip('/')}/v1/chat/completions"
        self._timeout_s = timeout_s
        self._schema = PageExtractionResult.model_json_schema()

    def extract_page(self, page: PageInput) -> list[Transaction]:
        payload = self._build_payload(page)
        raw_content = self._post_chat_completion(payload)

        try:
            parsed = PageExtractionResult.model_validate_json(raw_content)
        except Exception as exc:
            raise LLMClientError(
                f"Schema validation failed for {page.source_file} (page {page.page_number}): {exc}"
            ) from exc

        transactions: list[Transaction] = []
        for item in parsed.transactions:
            amount = _parse_amount(item.amount)
            if amount is None or amount == Decimal("0"):
                continue

            counterparty = _clean_text(item.counterparty) or "Unknown"
            description = _clean_text(item.description)

            transactions.append(
                Transaction(
                    date=_clean_text(item.date),
                    counterparty=counterparty,
                    description=description,
                    direction=item.direction,
                    amount=amount,
                    balance=_parse_balance(item.balance),
                    source_file=page.source_file,
                    page_number=page.page_number,
                )
            )

        return transactions

    def _build_payload(self, page: PageInput) -> dict[str, Any]:
        if page.mode == "text":
            messages: list[dict[str, Any]] = [
                {"role": "system", "content": TEXT_SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": (
                        "Extract all transactions from this bank statement page:\n\n"
                        f"{page.content}"
                    ),
                },
            ]
        elif page.mode == "image":
            mime_type = page.mime_type or "image/png"
            messages = [
                {"role": "system", "content": VISION_SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": f"data:{mime_type};base64,{page.content}"
                            },
                        },
                        {
                            "type": "text",
                            "text": "Read the bank statement table row by row and extract every transaction.",
                        },
                    ],
                },
            ]
        else:
            raise ValueError(f"Unsupported PageInput mode: {page.mode!r}")

        return {
            "model": "local",
            "temperature": 0.0,
            "chat_template_kwargs": {"enable_thinking": False},
            "messages": messages,
            "response_format": {
                "type": "json_schema",
                "json_schema": {
                    "name": "page_transactions",
                    "strict": True,
                    "schema": self._schema,
                },
            },
        }

    def _post_chat_completion(self, payload: dict[str, Any]) -> str:
        req = urllib.request.Request(
            self._endpoint,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=self._timeout_s) as resp:
                body = json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")
            raise LLMClientError(
                f"llama-server returned HTTP {exc.code}: {detail}"
            ) from exc
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            raise LLMClientError(
                f"Could not reach llama-server at {self._endpoint}: {exc}"
            ) from exc

        try:
            content = body["choices"][0]["message"]["content"]
        except (KeyError, IndexError, TypeError) as exc:
            raise LLMClientError(
                f"Unexpected response structure from llama-server: {body}"
            ) from exc

        if not isinstance(content, str) or not content.strip():
            raise LLMClientError("llama-server returned an empty response.")

        return content


def _clean_text(value: str) -> str:
    return " ".join(value.split())


def _parse_amount(raw: str | None) -> Decimal | None:
    if not raw:
        return None
    cleaned = (
        raw.upper()
        .replace("£", "")
        .replace("GBP", "")
        .replace(",", "")
        .replace("CR", "")
        .replace("DR", "")
        .strip()
    )
    try:
        return abs(Decimal(cleaned))
    except InvalidOperation:
        return None


def _parse_balance(raw: str | None) -> Decimal | None:
    if not raw:
        return None
    upper = raw.upper().strip()
    is_negative = (
        upper.startswith("-")
        or upper.endswith("-")
        or upper.endswith("DR")
        or upper.endswith("OD")
        or upper.endswith(" D")
    )
    cleaned = (
        upper.replace("£", "")
        .replace("GBP", "")
        .replace(",", "")
        .replace("CR", "")
        .replace("DR", "")
        .replace("OD", "")
        .replace("+", "")
        .replace("-", "")
        .strip()
    )
    if cleaned.endswith("D") or cleaned.endswith("C"):
        cleaned = cleaned[:-1].strip()

    try:
        value = abs(Decimal(cleaned))
    except InvalidOperation:
        return None

    return -value if is_negative else value
