from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from docx.table import Table, _Cell, _Row
from docx.text.paragraph import Paragraph

from src.models import AuditReport


@dataclass(frozen=True, kw_only=True)
class BrandConfig:
    """Centralized branding for DSG Home Finance (matched to dsgmortgages.com)."""

    company_name: str = "DSG Home Finance"
    tagline: str = "Mortgage Advice You Can Trust  ·  Whole-of-Market Advisers"
    website: str = "www.dsgmortgages.com"
    address: str = "139 Westbrook Avenue, Margate, Kent, CT9 5HH"
    phone: str = ""  # e.g. "01843 292935" once confirmed
    email: str = ""  # e.g. "info@dsgmortgages.com" once confirmed
    fca_notice: str = (
        "DSG Home Finance LTD is an Appointed Representative of Stonebridge Mortgage "
        "Solutions Ltd, which is authorised and regulated by the Financial Conduct Authority."
    )
    risk_warning: str = (
        "Your home may be repossessed if you do not keep up repayments on your mortgage."
    )
    logo_path: Path | None = Path("assets/dsg_logo.png")
    logo_height_mm: float = 13.5
    dark_masthead: bool = True  # Set False if assets/dsg_logo.png uses dark text on transparent/white

    # Serif headlines + clean sans-serif body/tables (universally installed cross-platform)
    heading_font: str = "Georgia"
    font_family: str = "Calibri"

    # Palette visually sampled from dsgmortgages.com — adjust here to match exact CSS variables
    primary_hex: str = "1D1D1F"       # Deep matte charcoal (header banner, table header, titles)
    accent_hex: str = "F29CB0"        # Signature blush pink (buttons, active nav, stripe accents)
    accent_dark_hex: str = "B84A69"   # Deeper rose for readable accent text on white backgrounds
    accent_soft_hex: str = "FDF2F5"   # Ultra-soft blush wash for the instruction callout
    surface_hex: str = "F6F6F7"       # Neutral warm off-white for KPI cards
    zebra_hex: str = "F6F6F7"         # Alternating table row tint
    border_hex: str = "E2E2E6"        # Soft neutral hairline dividers (matches calculator inputs)
    border_strong_hex: str = "C8C8D0" # Framed explanation box & signature lines
    text_hex: str = "232326"          # Primary body text
    muted_hex: str = "5C5C64"         # Secondary metadata & payment references

    # Semantic transaction direction colors (kept distinct from brand pink)
    in_text_hex: str = "166534"       # Money IN text
    in_bg_hex: str = "ECFDF3"         # Money IN badge tint
    out_text_hex: str = "991B1B"      # Money OUT text
    out_bg_hex: str = "FEF2F2"        # Money OUT badge tint


DEFAULT_BRAND = BrandConfig()

# A4 landscape (297mm x 210mm) with 14mm left/right margins = 269mm usable width
PAGE_WIDTH_MM = 297.0
PAGE_HEIGHT_MM = 210.0
MARGIN_X_MM = 14.0
CONTENT_WIDTH_MM = PAGE_WIDTH_MM - (2 * MARGIN_X_MM)

COLUMNS: tuple[tuple[str, float, WD_ALIGN_PARAGRAPH], ...] = (
    ("Date", 26.0, WD_ALIGN_PARAGRAPH.LEFT),
    ("In / Out", 19.0, WD_ALIGN_PARAGRAPH.CENTER),
    ("From / To", 52.0, WD_ALIGN_PARAGRAPH.LEFT),
    ("Details / Reference", 48.0, WD_ALIGN_PARAGRAPH.LEFT),
    ("Amount (£)", 27.0, WD_ALIGN_PARAGRAPH.RIGHT),
    ("Client Explanation", 97.0, WD_ALIGN_PARAGRAPH.LEFT),
)

# Canonical OOXML child ordering so Microsoft Word stays strictly schema-valid
_TBL_PR_ORDER = (
    "w:tblStyle",
    "w:tblpPr",
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
)
_TC_PR_ORDER = (
    "w:tcW",
    "w:gridSpan",
    "w:hMerge",
    "w:vMerge",
    "w:tcBorders",
    "w:shd",
    "w:noWrap",
    "w:tcMar",
    "w:textDirection",
    "w:tcFitText",
    "w:vAlign",
)


def export_docx(
    report: AuditReport,
    output_path: Path,
    client_name: str | None = None,
    brand: BrandConfig = DEFAULT_BRAND,
) -> Path:
    doc = Document()
    _configure_base_style(doc, brand)
    _configure_page_and_chrome(doc, brand, client_name)

    _add_masthead(doc, brand)
    _add_spacer(doc, 7)

    _add_title_block(doc, report, client_name, brand)
    _add_spacer(doc, 5)

    _add_kpi_strip(doc, report, brand)
    _add_spacer(doc, 5)

    _add_instruction_callout(doc, report.threshold, brand)
    _add_spacer(doc, 6)

    if not report.flagged_transactions:
        _add_empty_state(doc, report.threshold, brand)
    else:
        _add_transactions_table(doc, report, brand)
        _add_spacer(doc, 7)
        _add_confirmation_block(doc, client_name, brand)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


# ---------------------------------------------------------------------------
# Page Setup, Headers & Footers
# ---------------------------------------------------------------------------


def _configure_base_style(doc: DocxDocument, brand: BrandConfig) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = brand.font_family
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = _rgb(brand.text_hex)


def _configure_page_and_chrome(
    doc: DocxDocument,
    brand: BrandConfig,
    client_name: str | None,
) -> None:
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Mm(PAGE_WIDTH_MM)
    section.page_height = Mm(PAGE_HEIGHT_MM)
    section.left_margin = Mm(MARGIN_X_MM)
    section.right_margin = Mm(MARGIN_X_MM)
    section.top_margin = Mm(12)
    section.bottom_margin = Mm(15)
    section.header_distance = Mm(6)
    section.footer_distance = Mm(6)
    section.different_first_page_header_footer = True

    # Page 1 displays the full charcoal masthead in the body
    fp_hdr = section.first_page_header.paragraphs[0]
    fp_hdr.text = ""
    _zero_spacing(fp_hdr)

    # Pages 2+ use a clean, toner-friendly continuation header
    _build_continuation_header(section.header, brand, client_name)

    # Every page carries the regulatory footer + dynamic Page X of Y
    _build_footer(section.first_page_footer, brand)
    _build_footer(section.footer, brand)


def _build_continuation_header(
    header: object,
    brand: BrandConfig,
    client_name: str | None,
) -> None:
    p0 = header.paragraphs[0]  # type: ignore[attr-defined]
    tbl = header.add_table(rows=1, cols=2, width=Mm(CONTENT_WIDTH_MM))  # type: ignore[attr-defined]
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(tbl, (179.0, 90.0))
    _set_table_borders_none(tbl)
    p0._element.getparent().remove(p0._element)

    left, right = tbl.rows[0].cells
    _set_cell_borders(left, bottom=(brand.accent_hex, 8, "single"))
    _set_cell_borders(right, bottom=(brand.accent_hex, 8, "single"))
    _set_cell_margins(left, top=0, bottom=60, left=0, right=0)
    _set_cell_margins(right, top=0, bottom=60, left=0, right=0)

    lp = left.paragraphs[0]
    _zero_spacing(lp)
    r_brand = lp.add_run(brand.company_name.upper())
    _style_run(r_brand, brand.heading_font, 8.5, brand.primary_hex, bold=True)
    _set_char_spacing(r_brand, 14)
    r_sep = lp.add_run("   ·   Bank Statement Transaction Explanations")
    _style_run(r_sep, brand.font_family, 8.5, brand.muted_hex)

    rp = right.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _zero_spacing(rp)
    if client_name and client_name.strip():
        _style_run(rp.add_run(f"Client: {client_name.strip()}"), brand.font_family, 8.5, brand.muted_hex)


def _build_footer(footer: object, brand: BrandConfig) -> None:
    p0 = footer.paragraphs[0]  # type: ignore[attr-defined]
    tbl = footer.add_table(rows=1, cols=2, width=Mm(CONTENT_WIDTH_MM))  # type: ignore[attr-defined]
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(tbl, (229.0, 40.0))
    _set_table_borders_none(tbl)
    p0._element.getparent().remove(p0._element)

    left, right = tbl.rows[0].cells
    _set_cell_borders(left, top=(brand.border_hex, 4, "single"))
    _set_cell_borders(right, top=(brand.border_hex, 4, "single"))
    _set_cell_margins(left, top=70, bottom=0, left=0, right=120)
    _set_cell_margins(right, top=70, bottom=0, left=0, right=0)
    left.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    right.vertical_alignment = WD_ALIGN_VERTICAL.TOP

    lp = left.paragraphs[0]
    _zero_spacing(lp)
    _style_run(lp.add_run(brand.risk_warning), brand.font_family, 7.0, brand.primary_hex, bold=True)

    lp2 = left.add_paragraph()
    lp2.paragraph_format.space_before = Pt(1.5)
    lp2.paragraph_format.space_after = Pt(0)
    _style_run(lp2.add_run(brand.fca_notice), brand.font_family, 6.75, brand.muted_hex)

    rp = right.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _zero_spacing(rp)
    _style_run(rp.add_run("Page "), brand.font_family, 7.5, brand.muted_hex)
    _add_field_run(rp, "PAGE", brand.font_family, 7.5, brand.primary_hex, bold=True)
    _style_run(rp.add_run(" of "), brand.font_family, 7.5, brand.muted_hex)
    _add_field_run(rp, "NUMPAGES", brand.font_family, 7.5, brand.primary_hex, bold=True)


# ---------------------------------------------------------------------------
# Page 1 Sections
# ---------------------------------------------------------------------------


def _add_masthead(doc: DocxDocument, brand: BrandConfig) -> None:
    """Header banner + flush blush-pink accent strip combined in one table to prevent seams."""
    tbl = doc.add_table(rows=2, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(tbl, (165.0, 104.0))
    _set_table_borders_none(tbl)
    _prevent_row_split(tbl.rows[0])
    _prevent_row_split(tbl.rows[1])

    left, right = tbl.rows[0].cells

    if brand.dark_masthead:
        header_bg = brand.primary_hex
        tagline_color = "D4D4D8"
        web_color = brand.accent_hex
        contact_color = "C8C8D0"
        wordmark_primary = "FFFFFF"
        wordmark_accent = brand.accent_hex
        _set_cell_margins(left, top=190, bottom=180, left=240, right=140)
        _set_cell_margins(right, top=190, bottom=180, left=140, right=240)
    else:
        header_bg = "FFFFFF"
        tagline_color = brand.muted_hex
        web_color = brand.accent_dark_hex
        contact_color = brand.muted_hex
        wordmark_primary = brand.primary_hex
        wordmark_accent = brand.accent_dark_hex
        _set_cell_margins(left, top=30, bottom=140, left=0, right=140)
        _set_cell_margins(right, top=30, bottom=140, left=140, right=0)

    _set_cell_shading(left, header_bg)
    _set_cell_shading(right, header_bg)
    left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    lp = left.paragraphs[0]
    _zero_spacing(lp)
    resolved_logo = _resolve_logo_path(brand.logo_path)
    if resolved_logo is not None:
        lp.add_run().add_picture(str(resolved_logo), height=Mm(brand.logo_height_mm))
    else:
        parts = brand.company_name.split(" ", 1)
        r1 = lp.add_run(parts[0].lower())
        _style_run(r1, brand.heading_font, 24, wordmark_accent, bold=True)
        if len(parts) > 1:
            r2 = lp.add_run(f"   {parts[1].upper()}")
            _style_run(r2, brand.font_family, 10.5, wordmark_primary, bold=True)
            _set_char_spacing(r2, 26)

    if brand.tagline:
        tp = left.add_paragraph()
        tp.paragraph_format.space_before = Pt(3.5)
        tp.paragraph_format.space_after = Pt(0)
        _style_run(tp.add_run(brand.tagline), brand.font_family, 8.25, tagline_color)

    # Right contact block — omits blank optional fields cleanly
    contact_lines = [
        line for line in (brand.website, brand.phone, brand.email, brand.address) if line.strip()
    ]
    for idx, line in enumerate(contact_lines):
        cp = right.paragraphs[0] if idx == 0 else right.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        cp.paragraph_format.space_before = Pt(0 if idx == 0 else 2)
        cp.paragraph_format.space_after = Pt(0)
        is_web = idx == 0 and line == brand.website
        _style_run(
            cp.add_run(line),
            brand.font_family,
            8.75 if is_web else 8.0,
            web_color if is_web else contact_color,
            bold=is_web,
        )

    # Merged blush-pink bottom accent bar
    bar_cell = tbl.rows[1].cells[0].merge(tbl.rows[1].cells[1])
    _set_cell_width(bar_cell, CONTENT_WIDTH_MM)
    _set_cell_shading(bar_cell, brand.accent_hex)
    _set_cell_margins(bar_cell, top=0, bottom=0, left=0, right=0)
    _set_row_height(tbl.rows[1], 56, exact=True)  # ~1mm crisp pink rule
    bp = bar_cell.paragraphs[0]
    _zero_spacing(bp)
    bp.paragraph_format.line_spacing = Pt(1)
    _style_run(bp.add_run(""), brand.font_family, 1, brand.accent_hex)


def _add_title_block(
    doc: DocxDocument,
    report: AuditReport,
    client_name: str | None,
    brand: BrandConfig,
) -> None:
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_before = Pt(0)
    title_p.paragraph_format.space_after = Pt(2.5)
    _style_run(
        title_p.add_run("Bank Statement Transaction Explanations"),
        brand.heading_font,
        17.0,
        brand.primary_hex,
        bold=True,
    )

    meta_parts: list[str] = []
    if client_name and client_name.strip():
        meta_parts.append(f"Prepared for {client_name.strip()}")
    meta_parts.append(f"Date: {date.today().strftime('%d %b %Y')}")
    file_count = len(report.source_files)
    if file_count == 1:
        meta_parts.append(f"Source: {report.source_files[0]}")
    elif file_count > 1:
        meta_parts.append(f"Statements reviewed: {file_count}")

    meta_p = doc.add_paragraph()
    _zero_spacing(meta_p)
    _style_run(meta_p.add_run("   ·   ".join(meta_parts)), brand.font_family, 9.0, brand.muted_hex)


def _add_kpi_strip(doc: DocxDocument, report: AuditReport, brand: BrandConfig) -> None:
    flagged = report.flagged_transactions
    total_in = sum((tx.amount for tx in flagged if tx.direction == "IN"), Decimal("0.00"))
    total_out = sum((tx.amount for tx in flagged if tx.direction == "OUT"), Decimal("0.00"))

    cards = (
        ("ITEMS TO EXPLAIN", str(len(flagged)), brand.primary_hex),
        ("FLAG THRESHOLD", f"£{report.threshold:,.2f}+", brand.primary_hex),
        ("TOTAL FLAGGED IN", f"£{total_in:,.2f}", brand.in_text_hex),
        ("TOTAL FLAGGED OUT", f"£{total_out:,.2f}", brand.out_text_hex),
    )

    tbl = doc.add_table(rows=1, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(tbl, (67.0, 67.0, 67.5, 67.5))
    _set_table_borders_none(tbl)
    _prevent_row_split(tbl.rows[0])

    for idx, (label, value, value_hex) in enumerate(cards):
        cell = tbl.rows[0].cells[idx]
        left_b = (brand.border_hex, 4, "single") if idx == 0 else ("FFFFFF", 24, "single")
        right_b = (brand.border_hex, 4, "single") if idx == 3 else None
        _set_cell_borders(
            cell,
            top=(brand.accent_hex, 12, "single"),
            bottom=(brand.border_hex, 4, "single"),
            left=left_b,
            right=right_b,
        )
        _set_cell_shading(cell, brand.surface_hex)
        _set_cell_margins(cell, top=95, bottom=95, left=145, right=120)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        lp = cell.paragraphs[0]
        _zero_spacing(lp)
        r_lbl = lp.add_run(label)
        _style_run(r_lbl, brand.font_family, 7.0, brand.muted_hex, bold=True)
        _set_char_spacing(r_lbl, 12)

        vp = cell.add_paragraph()
        vp.paragraph_format.space_before = Pt(2)
        vp.paragraph_format.space_after = Pt(0)
        _style_run(vp.add_run(value), brand.font_family, 13.5, value_hex, bold=True)


def _add_instruction_callout(
    doc: DocxDocument,
    threshold: Decimal,
    brand: BrandConfig,
) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(tbl, (CONTENT_WIDTH_MM,))
    _set_table_borders_none(tbl)
    _prevent_row_split(tbl.rows[0])

    cell = tbl.rows[0].cells[0]
    _set_cell_borders(
        cell,
        top=(brand.border_hex, 4, "single"),
        bottom=(brand.border_hex, 4, "single"),
        left=(brand.accent_hex, 24, "single"),
        right=(brand.border_hex, 4, "single"),
    )
    _set_cell_shading(cell, brand.accent_soft_hex)
    _set_cell_margins(cell, top=105, bottom=105, left=160, right=160)

    p = cell.paragraphs[0]
    _zero_spacing(p)
    p.paragraph_format.line_spacing = 1.15
    _style_run(p.add_run("What we need from you:  "), brand.font_family, 9.5, brand.primary_hex, bold=True)
    _style_run(
        p.add_run(
            f"As part of your mortgage assessment, lenders ask for a short, plain-English note "
            f"for transactions of £{threshold:,.2f} or more. Please complete the "
            f"“Client Explanation” box for each row below (for example: monthly salary, "
            f"transfer to your own savings account, gift from family towards your deposit, "
            f"or sale of a vehicle) and return this document to us."
        ),
        brand.font_family,
        9.25,
        brand.text_hex,
    )


def _add_empty_state(
    doc: DocxDocument,
    threshold: Decimal,
    brand: BrandConfig,
) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(tbl, (CONTENT_WIDTH_MM,))
    _set_table_borders_none(tbl)

    cell = tbl.rows[0].cells[0]
    _set_cell_borders(
        cell,
        top=(brand.border_hex, 4, "single"),
        bottom=(brand.border_hex, 4, "single"),
        left=(brand.border_hex, 4, "single"),
        right=(brand.border_hex, 4, "single"),
    )
    _set_cell_shading(cell, brand.surface_hex)
    _set_cell_margins(cell, top=180, bottom=180, left=160, right=160)

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _zero_spacing(p)
    _style_run(
        p.add_run(
            f"No transactions of £{threshold:,.2f} or more were identified across the supplied statements."
        ),
        brand.font_family,
        10.0,
        brand.muted_hex,
        italic=True,
    )


def _add_transactions_table(
    doc: DocxDocument,
    report: AuditReport,
    brand: BrandConfig,
) -> None:
    col_widths = tuple(width for _, width, _ in COLUMNS)
    table = doc.add_table(rows=1, cols=len(COLUMNS))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(table, col_widths)
    _set_table_borders_none(table)

    # Header row
    hdr_row = table.rows[0]
    _repeat_header_row(hdr_row)
    _prevent_row_split(hdr_row)

    for idx, (label, _, align) in enumerate(COLUMNS):
        cell = hdr_row.cells[idx]
        _set_cell_borders(cell, bottom=(brand.accent_hex, 16, "single"))
        _set_cell_shading(cell, brand.primary_hex)
        _set_cell_margins(cell, top=115, bottom=115, left=110, right=110)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        p = cell.paragraphs[0]
        p.alignment = align
        _zero_spacing(p)
        r = p.add_run(label.upper())
        _style_run(r, brand.font_family, 8.25, "FFFFFF", bold=True)
        _set_char_spacing(r, 8)

    # Data rows
    total_rows = len(report.flagged_transactions)
    for row_idx, tx in enumerate(report.flagged_transactions):
        row = table.add_row()
        _prevent_row_split(row)
        _set_row_height(row, 620, exact=False)  # Comfortable room for typed or handwritten notes

        is_last = row_idx == total_rows - 1
        row_bg = brand.zebra_hex if row_idx % 2 == 1 else "FFFFFF"
        bottom_border = (brand.primary_hex, 8, "single") if is_last else (brand.border_hex, 4, "single")

        values = (
            tx.date,
            tx.direction,
            tx.counterparty,
            tx.description,
            f"£{tx.amount:,.2f}",
            "",
        )

        for col_idx, (val, (_, _, align)) in enumerate(zip(values, COLUMNS)):
            cell = row.cells[col_idx]

            if col_idx == 5:
                # Crisp white input box for client explanations
                _set_cell_borders(
                    cell,
                    top=(brand.border_hex, 4, "single"),
                    bottom=bottom_border,
                    left=(brand.border_strong_hex, 6, "single"),
                    right=(brand.border_strong_hex, 4, "single"),
                )
                _set_cell_shading(cell, "FFFFFF")
            elif col_idx == 1:
                _set_cell_borders(cell, bottom=bottom_border)
                _set_cell_shading(cell, brand.in_bg_hex if tx.direction == "IN" else brand.out_bg_hex)
            else:
                _set_cell_borders(cell, bottom=bottom_border)
                _set_cell_shading(cell, row_bg)

            _set_cell_margins(cell, top=115, bottom=115, left=110, right=110)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p = cell.paragraphs[0]
            p.alignment = align
            _zero_spacing(p)

            if col_idx == 1:
                color = brand.in_text_hex if tx.direction == "IN" else brand.out_text_hex
                _style_run(p.add_run(val), brand.font_family, 8.25, color, bold=True)
            elif col_idx == 2:
                _style_run(p.add_run(val), brand.font_family, 9.25, brand.text_hex, bold=True)
            elif col_idx == 3:
                _style_run(p.add_run(val), brand.font_family, 8.75, brand.muted_hex)
            elif col_idx == 4:
                _style_run(p.add_run(val), brand.font_family, 9.5, brand.primary_hex, bold=True)
            else:
                _style_run(p.add_run(val), brand.font_family, 9.0, brand.text_hex)


def _add_confirmation_block(
    doc: DocxDocument,
    client_name: str | None,
    brand: BrandConfig,
) -> None:
    intro = doc.add_paragraph()
    intro.paragraph_format.space_before = Pt(0)
    intro.paragraph_format.space_after = Pt(8)
    intro.paragraph_format.keep_with_next = True
    _style_run(
        intro.add_run("Client Confirmation  ·  "),
        brand.heading_font,
        9.0,
        brand.primary_hex,
        bold=True,
    )
    _style_run(
        intro.add_run("I confirm that the explanations provided above are accurate to the best of my knowledge."),
        brand.font_family,
        8.75,
        brand.muted_hex,
    )

    tbl = doc.add_table(rows=2, cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_fixed_layout(tbl, (95.0, 14.0, 95.0, 14.0, 51.0))
    _set_table_borders_none(tbl)
    _prevent_row_split(tbl.rows[0])
    _prevent_row_split(tbl.rows[1])
    _set_row_height(tbl.rows[0], 340, exact=False)

    prefill_name = client_name.strip() if client_name and client_name.strip() else ""
    fields = (
        (0, prefill_name, "FULL NAME"),
        (2, "", "SIGNATURE"),
        (4, "", "DATE"),
    )

    for col_idx, val, label in fields:
        top_cell = tbl.rows[0].cells[col_idx]
        bot_cell = tbl.rows[1].cells[col_idx]
        _set_cell_borders(top_cell, bottom=(brand.border_strong_hex, 6, "single"))
        _set_cell_margins(top_cell, top=20, bottom=35, left=0, right=0)
        top_cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        tp = top_cell.paragraphs[0]
        _zero_spacing(tp)
        _style_run(tp.add_run(val), brand.font_family, 9.5, brand.text_hex)

        _set_cell_margins(bot_cell, top=35, bottom=0, left=0, right=0)
        bp = bot_cell.paragraphs[0]
        _zero_spacing(bp)
        r = bp.add_run(label)
        _style_run(r, brand.font_family, 7.0, brand.muted_hex, bold=True)
        _set_char_spacing(r, 10)

    for spacer_col in (1, 3):
        for r_idx in (0, 1):
            sc = tbl.rows[r_idx].cells[spacer_col]
            _set_cell_margins(sc, top=0, bottom=0, left=0, right=0)
            _zero_spacing(sc.paragraphs[0])


# ---------------------------------------------------------------------------
# Path, OOXML & Typography Helpers
# ---------------------------------------------------------------------------


def _resolve_logo_path(logo_path: Path | None) -> Path | None:
    if logo_path is None:
        return None
    if logo_path.is_file():
        return logo_path
    if not logo_path.is_absolute():
        repo_relative = Path(__file__).resolve().parent.parent / logo_path
        if repo_relative.is_file():
            return repo_relative
    return None


def _rgb(hex_color: str) -> RGBColor:
    cleaned = hex_color.lstrip("#")
    return RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def _mm_to_dxa(mm: float) -> int:
    return int(round(mm * 1440.0 / 25.4))


def _style_run(
    run: object,
    font_family: str,
    size_pt: float,
    hex_color: str,
    *,
    bold: bool = False,
    italic: bool = False,
) -> None:
    run.font.name = font_family  # type: ignore[attr-defined]
    run.font.size = Pt(size_pt)  # type: ignore[attr-defined]
    run.font.color.rgb = _rgb(hex_color)  # type: ignore[attr-defined]
    run.bold = bold  # type: ignore[attr-defined]
    run.italic = italic  # type: ignore[attr-defined]


def _set_char_spacing(run: object, twips: int) -> None:
    r_pr = run._r.get_or_add_rPr()  # type: ignore[attr-defined]
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:val"), str(twips))
    r_pr.append(spacing)


def _zero_spacing(paragraph: Paragraph) -> None:
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)


def _add_spacer(doc: DocxDocument, height_pt: float) -> None:
    p = doc.add_paragraph()
    _zero_spacing(p)
    p.paragraph_format.line_spacing = Pt(height_pt)
    r = p.add_run("")
    r.font.size = Pt(1)


def _add_field_run(
    paragraph: Paragraph,
    field_name: str,
    font_family: str,
    size_pt: float,
    hex_color: str,
    *,
    bold: bool = False,
) -> None:
    for kind in ("begin", "instr", "separate", "end"):
        run = paragraph.add_run()
        _style_run(run, font_family, size_pt, hex_color, bold=bold)
        if kind == "instr":
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = f" {field_name} "
            run._r.append(instr)
        else:
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), kind)
            run._r.append(fld)


def _set_ordered_child(parent: object, element: object, order: tuple[str, ...]) -> None:
    tag = element.tag  # type: ignore[attr-defined]
    existing = parent.find(tag)  # type: ignore[attr-defined]
    if existing is not None:
        parent.remove(existing)  # type: ignore[attr-defined]

    if tag not in order:
        parent.append(element)  # type: ignore[attr-defined]
        return

    target_idx = order.index(tag)
    for idx, child in enumerate(list(parent)):  # type: ignore[arg-type]
        if child.tag in order and order.index(child.tag) > target_idx:
            parent.insert(idx, element)  # type: ignore[attr-defined]
            return
    parent.append(element)  # type: ignore[attr-defined]


def _set_cell_width(cell: _Cell, width_mm: float) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = OxmlElement("w:tcW")
    tc_w.set(qn("w:w"), str(_mm_to_dxa(width_mm)))
    tc_w.set(qn("w:type"), "dxa")
    _set_ordered_child(tc_pr, tc_w, _TC_PR_ORDER)


def _set_table_fixed_layout(table: Table, col_widths_mm: tuple[float, ...]) -> None:
    table.autofit = False
    total_dxa = sum(_mm_to_dxa(w) for w in col_widths_mm)

    tbl_pr = table._tbl.tblPr
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(total_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    _set_ordered_child(tbl_pr, tbl_w, _TBL_PR_ORDER)

    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    _set_ordered_child(tbl_pr, tbl_layout, _TBL_PR_ORDER)

    old_grid = table._tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        table._tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w_mm in col_widths_mm:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(_mm_to_dxa(w_mm)))
        new_grid.append(grid_col)
    tbl_pr.addnext(new_grid)

    for row in table.rows:
        for idx, w_mm in enumerate(col_widths_mm):
            _set_cell_width(row.cells[idx], w_mm)


def _set_table_borders_none(table: Table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    _set_ordered_child(tbl_pr, borders, _TBL_PR_ORDER)


def _set_cell_borders(
    cell: _Cell,
    *,
    top: tuple[str, int, str] | None = None,
    bottom: tuple[str, int, str] | None = None,
    left: tuple[str, int, str] | None = None,
    right: tuple[str, int, str] | None = None,
) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{side}")
        if spec is None:
            el.set(qn("w:val"), "none")
            el.set(qn("w:sz"), "0")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "auto")
        else:
            color_hex, sz, val = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color_hex)
        borders.append(el)
    _set_ordered_child(tc_pr, borders, _TC_PR_ORDER)


def _set_cell_shading(cell: _Cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    _set_ordered_child(tc_pr, shd, _TC_PR_ORDER)


def _set_cell_margins(cell: _Cell, *, top: int, bottom: int, left: int, right: int) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    _set_ordered_child(tc_pr, tc_mar, _TC_PR_ORDER)


def _repeat_header_row(row: _Row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))


def _prevent_row_split(row: _Row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def _set_row_height(row: _Row, dxa: int, *, exact: bool = False) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_height = OxmlElement("w:trHeight")
    tr_height.set(qn("w:val"), str(dxa))
    tr_height.set(qn("w:hRule"), "exact" if exact else "atLeast")
    tr_pr.append(tr_height)
