#!/usr/bin/env python3
"""Build encrypted 国际舆情日报 deliverables and the updated resource pool."""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from copy import copy
from datetime import date
from pathlib import Path
from typing import Iterable


BASE_ISSUE_DATE = date(2026, 5, 2)
BASE_ISSUE_NUMBER = 1156
DEFAULT_PASSWORD = "sz22222"
CHINESE_NUMERALS = "一二三四五六七八九十"
PASSWORD_ENV_VAR = "INTERNATIONAL_DAILY_PASSWORD"


def load_runtime_dependencies() -> None:
    global msoffcrypto, Document, OxmlElement, load_workbook, PdfReader, PdfWriter
    try:
        import msoffcrypto
        from docx import Document
        from docx.oxml import OxmlElement
        from openpyxl import load_workbook
        from pypdf import PdfReader, PdfWriter
    except ImportError as exc:
        missing = exc.name or "required package"
        raise SystemExit(
            f"Missing dependency: {missing}. Install with: "
            f"{sys.executable} -m pip install python-docx openpyxl pypdf "
            "msoffcrypto-tool cryptography"
        ) from exc


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate encrypted 日报-MMDD DOCX/PDF and updated resource pool XLSX."
    )
    parser.add_argument("--topics", required=True, type=Path, help="选题 DOCX path")
    parser.add_argument("--pool", required=True, type=Path, help="旧资源池 XLSX path")
    parser.add_argument("--body-json", required=True, type=Path, help="JSON with paragraphs")
    parser.add_argument("--out-dir", required=True, type=Path, help="Output directory")
    parser.add_argument(
        "--password",
        default=os.environ.get(PASSWORD_ENV_VAR, DEFAULT_PASSWORD),
        help=f"Output password. Defaults to ${PASSWORD_ENV_VAR}, then {DEFAULT_PASSWORD}.",
    )
    parser.add_argument("--year", type=int, default=2026)
    parser.add_argument("--issue", type=int, default=None)
    parser.add_argument(
        "--template",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "assets" / "daily-template.docx",
    )
    parser.add_argument(
        "--render-dir",
        type=Path,
        default=None,
        help="Optional directory for encrypted PDF page PNG render check.",
    )
    return parser.parse_args()


def parse_month_day(path: Path) -> tuple[int, int]:
    match = re.search(r"(\d{1,2})月(\d{1,2})日", path.name)
    if not match:
        raise SystemExit(f"Cannot parse month/day from topics filename: {path.name}")
    month = int(match.group(1))
    day = int(match.group(2))
    date(2026, month, day)  # validates month/day shape independent of configured year
    return month, day


def issue_for(year: int, month: int, day: int, explicit_issue: int | None) -> int:
    if explicit_issue is not None:
        return explicit_issue
    target = date(year, month, day)
    return BASE_ISSUE_NUMBER + (target - BASE_ISSUE_DATE).days


def clean_title(text: str) -> str:
    text = text.strip()
    text = re.sub(r"^[\s\t•·●○\-–—]+", "", text)
    text = re.sub(r"^\d{1,2}[、.．]\s*", "", text)
    return text.strip()


def is_url(text: str) -> bool:
    return bool(re.match(r"^https?://", text.strip(), flags=re.I))


def extract_topics(path: Path) -> list[tuple[str, str]]:
    doc = Document(str(path))
    lines = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
    pairs: list[tuple[str, str]] = []
    pending_title: str | None = None

    for raw in lines:
        text = raw.strip()
        if "国际舆情日报选题" in text and not is_url(text):
            continue
        if is_url(text):
            if not pending_title:
                raise SystemExit(f"URL without preceding title: {text}")
            pairs.append((pending_title, text))
            pending_title = None
        else:
            pending_title = clean_title(text)

    if pending_title:
        raise SystemExit(f"Title without following URL: {pending_title}")
    if not pairs:
        raise SystemExit(f"No topic title/link pairs found in {path}")
    return pairs


def load_body(path: Path, expected_count: int) -> list[str]:
    data = json.loads(path.read_text(encoding="utf-8"))
    paragraphs = data.get("paragraphs")
    if not isinstance(paragraphs, list) or not all(isinstance(p, str) for p in paragraphs):
        raise SystemExit('body JSON must be: {"paragraphs": ["一、...", ...]}')
    paragraphs = [p.strip() for p in paragraphs if p.strip()]
    if len(paragraphs) != expected_count:
        raise SystemExit(
            f"Body paragraph count ({len(paragraphs)}) must match topic count ({expected_count})."
        )
    for idx, paragraph in enumerate(paragraphs, start=1):
        expected = CHINESE_NUMERALS[idx - 1] + "、"
        if idx <= len(CHINESE_NUMERALS) and not paragraph.startswith(expected):
            raise SystemExit(f"Paragraph {idx} must start with {expected!r}: {paragraph[:30]}")
    return paragraphs


def replace_paragraph_text(paragraph, text: str) -> None:
    if not paragraph.runs:
        paragraph.add_run(text)
        return
    paragraph.runs[0].text = text
    for run in list(paragraph.runs[1:]):
        paragraph._p.remove(run._r)


def copy_paragraph_format(dst, src) -> None:
    dst.style = src.style
    dst.alignment = src.alignment
    dst_pf = dst.paragraph_format
    src_pf = src.paragraph_format
    for attr in (
        "first_line_indent",
        "left_indent",
        "right_indent",
        "space_before",
        "space_after",
        "line_spacing",
        "line_spacing_rule",
        "keep_together",
        "keep_with_next",
        "page_break_before",
        "widow_control",
    ):
        try:
            setattr(dst_pf, attr, getattr(src_pf, attr))
        except Exception:
            pass


def copy_run_format(dst_run, src_run) -> None:
    dst_run.bold = src_run.bold
    dst_run.italic = src_run.italic
    dst_run.underline = src_run.underline
    if src_run.font.size is not None:
        dst_run.font.size = src_run.font.size
    if src_run.font.name is not None:
        dst_run.font.name = src_run.font.name
    if src_run._element.rPr is not None and src_run._element.rPr.rFonts is not None:
        dst_rpr = dst_run._element.get_or_add_rPr()
        if dst_rpr.rFonts is None:
            dst_rpr.insert(0, OxmlElement("w:rFonts"))
        for key, value in src_run._element.rPr.rFonts.attrib.items():
            dst_rpr.rFonts.set(key, value)


def remove_paragraph(paragraph) -> None:
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None


def build_docx(
    template_path: Path,
    output_path: Path,
    year: int,
    month: int,
    day: int,
    issue: int,
    body: list[str],
) -> None:
    if not template_path.exists():
        raise SystemExit(f"Template not found: {template_path}")
    doc = Document(str(template_path))
    if not doc.paragraphs:
        raise SystemExit(f"Template has no paragraphs: {template_path}")

    header = f"第{issue}期                            {year}年{month}月{day}日"
    replace_paragraph_text(doc.paragraphs[0], header)

    if len(doc.paragraphs) < 2:
        raise SystemExit("Template must contain at least one body paragraph.")
    body_template = doc.paragraphs[1]
    template_run = body_template.runs[0] if body_template.runs else None

    while len(doc.paragraphs) < len(body) + 1:
        new_p = doc.add_paragraph()
        copy_paragraph_format(new_p, body_template)
        if template_run is not None:
            new_run = new_p.add_run("")
            copy_run_format(new_run, template_run)

    for paragraph, text in zip(doc.paragraphs[1 : len(body) + 1], body):
        replace_paragraph_text(paragraph, text)
        if template_run is not None and paragraph.runs:
            copy_run_format(paragraph.runs[0], template_run)

    for paragraph in list(doc.paragraphs[len(body) + 1 :]):
        remove_paragraph(paragraph)

    doc.save(str(output_path))


def require_executable(name: str) -> str:
    path = shutil.which(name)
    if not path:
        raise SystemExit(f"Required executable not found in PATH: {name}")
    return path


def convert_docx_to_pdf(docx_path: Path, out_dir: Path) -> Path:
    soffice = require_executable("soffice")
    cmd = [
        soffice,
        "--headless",
        "--invisible",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        str(out_dir),
        str(docx_path),
    ]
    proc = subprocess.run(cmd, text=True, capture_output=True)
    if proc.returncode != 0:
        raise SystemExit(
            "LibreOffice PDF export failed.\nSTDOUT:\n"
            + proc.stdout
            + "\nSTDERR:\n"
            + proc.stderr
        )
    pdf_path = out_dir / f"{docx_path.stem}.pdf"
    if not pdf_path.exists():
        raise SystemExit(f"LibreOffice did not produce expected PDF: {pdf_path}")
    return pdf_path


def encrypt_docx(input_docx: Path, output_docx: Path, password: str) -> None:
    with input_docx.open("rb") as src, output_docx.open("wb") as dst:
        office = msoffcrypto.OfficeFile(src)
        office.encrypt(password, dst)


def encrypt_pdf(input_pdf: Path, output_pdf: Path, password: str) -> None:
    reader = PdfReader(str(input_pdf))
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    try:
        writer.encrypt(user_password=password, owner_password=password, algorithm="AES-256")
    except Exception as exc:
        raise SystemExit(
            "PDF AES-256 encryption failed. Ensure cryptography is installed: "
            f"{sys.executable} -m pip install cryptography\n{exc}"
        ) from exc
    with output_pdf.open("wb") as dst:
        writer.write(dst)


def validate_docx_password(path: Path, password: str) -> None:
    with path.open("rb") as src:
        office = msoffcrypto.OfficeFile(src)
        if not office.is_encrypted():
            raise SystemExit(f"DOCX is not encrypted: {path}")
        try:
            office.load_key(password="wrong-password")
            office.decrypt(io.BytesIO())
            raise SystemExit("DOCX unexpectedly decrypted with wrong password.")
        except Exception:
            pass
    with path.open("rb") as src:
        office = msoffcrypto.OfficeFile(src)
        office.load_key(password=password)
        out = io.BytesIO()
        office.decrypt(out)
        if not out.getvalue().startswith(b"PK"):
            raise SystemExit("DOCX decrypted bytes are not a valid OOXML zip.")


def validate_pdf_password_and_pages(path: Path, password: str) -> int:
    reader = PdfReader(str(path))
    if not reader.is_encrypted:
        raise SystemExit(f"PDF is not encrypted: {path}")
    if reader.decrypt("wrong-password") != 0:
        raise SystemExit("PDF unexpectedly decrypted with wrong password.")
    reader = PdfReader(str(path))
    if reader.decrypt(password) == 0:
        raise SystemExit("PDF did not decrypt with the configured password.")
    pages = len(reader.pages)
    if pages != 1:
        raise SystemExit(
            f"Final PDF has {pages} pages; shorten the report body and rerun until it is 1 page."
        )
    return pages


def find_last_data_row(ws) -> int:
    for row in range(ws.max_row, 1, -1):
        if any(ws.cell(row, col).value is not None for col in range(1, min(ws.max_column, 4) + 1)):
            return row
    raise SystemExit("Could not find data rows in resource pool.")


def find_style_row(ws) -> int:
    for row in range(ws.max_row, 1, -1):
        if ws.cell(row, 4).value == "是":
            return row
    return find_last_data_row(ws)


def copy_row_style(ws, src_row: int, dst_row: int) -> None:
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for col in range(1, ws.max_column + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)
        dst.alignment = copy(src.alignment)
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)


def extend_auto_filter(ws) -> None:
    if not ws.auto_filter.ref:
        return
    match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)$", ws.auto_filter.ref)
    if match:
        col_1, row_1, col_2, _row_2 = match.groups()
        ws.auto_filter.ref = f"{col_1}{row_1}:{col_2}{ws.max_row}"


def update_resource_pool(input_pool: Path, output_pool: Path, topics: list[tuple[str, str]]) -> None:
    wb = load_workbook(input_pool)
    ws = wb.active
    last_row = find_last_data_row(ws)
    style_row = find_style_row(ws)
    last_serial = ws.cell(last_row, 1).value
    if not isinstance(last_serial, int):
        raise SystemExit(f"Last serial in column A is not an integer: {last_serial!r}")

    for offset, (title, url) in enumerate(topics, start=1):
        row = last_row + offset
        copy_row_style(ws, style_row, row)
        ws.cell(row, 1).value = last_serial + offset
        ws.cell(row, 2).value = title
        ws.cell(row, 3).value = url
        ws.cell(row, 3).hyperlink = url
        ws.cell(row, 4).value = "是"
        for col in range(5, ws.max_column + 1):
            ws.cell(row, col).value = None

    extend_auto_filter(ws)
    wb.save(output_pool)


def validate_xlsx(path: Path, appended_count: int) -> None:
    with zipfile.ZipFile(path) as archive:
        bad = archive.testzip()
    if bad:
        raise SystemExit(f"XLSX zip validation failed at member: {bad}")
    wb = load_workbook(path, read_only=False, data_only=False)
    ws = wb.active
    first_appended = ws.max_row - appended_count + 1
    for row in range(first_appended, ws.max_row + 1):
        link_cell = ws.cell(row, 3)
        if ws.cell(row, 4).value != "是":
            raise SystemExit(f"Expected column D to be 是 at row {row}")
        if link_cell.value and (
            link_cell.hyperlink is None or link_cell.hyperlink.target != link_cell.value
        ):
            raise SystemExit(f"Hyperlink mismatch at row {row}")


def render_pdf_if_requested(pdf_path: Path, password: str, render_dir: Path | None) -> None:
    if render_dir is None:
        return
    pdftoppm = require_executable("pdftoppm")
    render_dir.mkdir(parents=True, exist_ok=True)
    prefix = render_dir / pdf_path.stem
    cmd = [pdftoppm, "-upw", password, "-r", "200", "-png", str(pdf_path), str(prefix)]
    proc = subprocess.run(cmd, text=True, capture_output=True)
    if proc.returncode != 0:
        raise SystemExit(f"pdftoppm render failed:\n{proc.stderr}")


def output_names(month: int, day: int) -> tuple[str, str, str]:
    mmdd = f"{month:02d}{day:02d}"
    return (
        f"日报-{mmdd}.docx",
        f"日报-{mmdd}.pdf",
        f"国际舆情热点日报资源池（{month}月{day}日更新）.xlsx",
    )


def ensure_inputs_exist(paths: Iterable[Path]) -> None:
    for path in paths:
        if not path.exists():
            raise SystemExit(f"Input not found: {path}")


def main() -> None:
    args = parse_args()
    load_runtime_dependencies()
    ensure_inputs_exist([args.topics, args.pool, args.body_json, args.template])
    args.out_dir.mkdir(parents=True, exist_ok=True)

    month, day = parse_month_day(args.topics)
    issue = issue_for(args.year, month, day, args.issue)
    topics = extract_topics(args.topics)
    body = load_body(args.body_json, len(topics))

    docx_name, pdf_name, pool_name = output_names(month, day)
    final_docx = args.out_dir / docx_name
    final_pdf = args.out_dir / pdf_name
    final_pool = args.out_dir / pool_name

    with tempfile.TemporaryDirectory(prefix="international_daily_") as tmp_name:
        tmp = Path(tmp_name)
        plain_docx = tmp / docx_name
        plain_pdf = tmp / pdf_name
        encrypted_docx = tmp / f"encrypted-{docx_name}"
        encrypted_pdf = tmp / f"encrypted-{pdf_name}"
        updated_pool = tmp / pool_name

        build_docx(args.template, plain_docx, args.year, month, day, issue, body)
        exported_pdf = convert_docx_to_pdf(plain_docx, tmp)
        exported_pdf.replace(plain_pdf)

        encrypt_pdf(plain_pdf, encrypted_pdf, args.password)
        pages = validate_pdf_password_and_pages(encrypted_pdf, args.password)
        encrypt_docx(plain_docx, encrypted_docx, args.password)
        validate_docx_password(encrypted_docx, args.password)

        update_resource_pool(args.pool, updated_pool, topics)
        validate_xlsx(updated_pool, len(topics))

        shutil.copyfile(encrypted_docx, final_docx)
        shutil.copyfile(encrypted_pdf, final_pdf)
        shutil.copyfile(updated_pool, final_pool)

    render_pdf_if_requested(final_pdf, args.password, args.render_dir)

    summary = {
        "date": f"{args.year}-{month:02d}-{day:02d}",
        "issue": issue,
        "topics": len(topics),
        "pages": pages,
        "outputs": {
            "docx": str(final_docx),
            "pdf": str(final_pdf),
            "pool": str(final_pool),
        },
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
