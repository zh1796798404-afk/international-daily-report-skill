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
from calendar import isleap
from copy import copy, deepcopy
from datetime import date, datetime, timedelta
from pathlib import Path
from unicodedata import normalize
from urllib.parse import parse_qsl, unquote, urlsplit
from zoneinfo import ZoneInfo


ASSETS = Path(__file__).resolve().parents[1] / "assets"
ISSUE_PROPERTY = "InternationalDailyIssue"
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
            f"{sys.executable} -m pip install python-docx 'openpyxl>=3.1' pypdf "
            "msoffcrypto-tool cryptography"
        ) from exc


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="根据前一日资源池编制国际舆情日报")
    parser.add_argument("--pool", required=True, type=Path, help="上期资源池 XLSX")
    parser.add_argument("--inspect-pool", action="store_true", help="查看上期刊号和近期已采用选题")
    parser.add_argument("--body-json", type=Path, help="本期选题和正文，由助手准备")
    parser.add_argument("--topics", type=Path, help="如已有选题 DOCX，按其标题和链接编制")
    parser.add_argument("--out-dir", type=Path, help="默认在桌面创建本期文件夹")
    parser.add_argument("--password", default=os.environ.get(PASSWORD_ENV_VAR, DEFAULT_PASSWORD))
    parser.add_argument("--year", type=int, help="本期年份，用于跨年或补做历史日报")
    source = parser.add_mutually_exclusive_group()
    source.add_argument("--previous-report", type=Path, help="指定上期刊头所在 PDF 或 DOCX")
    source.add_argument("--previous-issue", type=int, help="已核实的上期期号")
    source.add_argument("--issue", type=int, help="用户明确指定的本期期号")
    parser.add_argument("--template", type=Path, default=ASSETS / "daily-template.docx")
    parser.add_argument("--render-dir", type=Path, help="存放校样的临时目录")
    args = parser.parse_args()
    if not args.inspect_pool and not args.body_json:
        parser.error("生成时须由助手准备 --body-json，选题前可先运行 --inspect-pool")
    if any(n is not None and n < 1 for n in (args.previous_issue, args.issue)):
        parser.error("期号必须是正整数")
    return args


def parse_month_day(path: Path) -> tuple[int, int]:
    match = re.search(r"(\d{1,2})月(\d{1,2})日", path.name)
    if not match:
        raise SystemExit(f"无法从文件名识别日期：{path.name}")
    return int(match[1]), int(match[2])


def report_date(args: argparse.Namespace) -> date:
    source = args.topics or args.pool
    month, day = parse_month_day(source)
    year_in_name = re.search(r"(\d{4})年\d{1,2}月", source.name)
    year_folder = re.fullmatch(r"(\d{4})(0[1-9]|1[0-2])", args.pool.parent.name)
    if args.year:
        year = args.year - int(not args.topics and (month, day) == (12, 31))
    elif year_in_name:
        year = int(year_in_name[1])
    elif year_folder:
        year = int(year_folder[1])
        # A December pool can arrive in a January chat folder, or vice versa.
        if month == 12 and year_folder[2] == "01":
            year -= 1
        elif month == 1 and year_folder[2] == "12":
            year += 1
    else:
        today = datetime.now(ZoneInfo("Asia/Shanghai")).date()
        years = range(today.year - 1, today.year + 2)
        choices = [date(y, month, day) for y in years if (month, day) != (2, 29) or isleap(y)]
        if not choices:
            raise SystemExit("请根据实际刊年指定 --year")
        year = min(choices, key=lambda d: abs((today - d).days)).year
    result = date(year, month, day)
    return result if args.topics else result + timedelta(days=1)


def read_header(path: Path, password: str) -> tuple[date, int]:
    if path.suffix.lower() == ".pdf":
        pdf = PdfReader(str(path))
        if pdf.is_encrypted and not pdf.decrypt(password):
            raise ValueError("上期 PDF 密码不匹配")
        text = pdf.pages[0].extract_text()
    else:
        if zipfile.is_zipfile(path):
            doc = Document(path)
        else:
            with path.open("rb") as stream:
                doc_file = msoffcrypto.OfficeFile(stream)
                doc_file.load_key(password=password)
                content = io.BytesIO()
                doc_file.decrypt(content)
                doc = Document(content)
        text = doc.paragraphs[0].text
    header = re.match(r"第(\d+)期(\d{4})年(\d{1,2})月(\d{1,2})日", re.sub(r"\s+", "", text))
    if not header or int(header[1]) < 1:
        raise ValueError("刊头未识别")
    return date(*map(int, header.groups()[1:])), int(header[1])


def issue_for(args: argparse.Namespace, target: date, stamp: str) -> tuple[int | None, str]:
    if args.issue:
        return args.issue, "指定本期期号"
    if args.previous_issue:
        return args.previous_issue + 1, "已核实的上期期号"
    previous = target - timedelta(days=1)
    if args.previous_report:
        when, number = read_header(args.previous_report, args.password)
        if when != previous:
            raise SystemExit(f"上期刊头日期为 {when}，预期 {previous}，请核对")
        return number + 1, str(args.previous_report)

    label = f"{previous.month}月{previous.day}日国际舆情日报"
    desktop = Path.home() / "Desktop"
    folders = [args.pool.parent, args.pool.parent.parent / label, desktop / label, desktop]
    if args.out_dir:
        folders.append(args.out_dir.parent / label)
    found = {}
    for folder in dict.fromkeys(folders):
        for path in folder.glob(f"日报-{previous:%m%d}*"):
            if path.suffix.lower() not in (".docx", ".pdf") or not path.is_file():
                continue
            try:
                when, number = read_header(path, args.password)
            except Exception as exc:
                print(f"无法读取刊头 {path.name}：{type(exc).__name__}", file=sys.stderr)
                continue
            if when == previous:
                found.setdefault(number, str(path))
    # Only use a stamp for the exact previous day. It may survive manual Excel edits.
    match = re.fullmatch(r"(\d{4}-\d{2}-\d{2})/([1-9]\d*)", stamp)
    if match and match[1] == previous.isoformat():
        found.setdefault(int(match[2]), "上期资源池文件属性")
    if len(found) > 1:
        return None, "上期刊号记录不一致，请核实正式版本并指定 --previous-report 或 --previous-issue"
    if found:
        number, source = next(iter(found.items()))
        return number + 1, source
    return None, "未找到同日刊头或有效的资源池期号，请先核实上期期号"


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


def read_pool(path: Path) -> tuple[list[tuple[str, str]], str]:
    book = load_workbook(path, read_only=True)
    try:
        rows = book.active.iter_rows(min_row=2, max_col=4, values_only=True)
        published = [
            (str(title).strip(), str(link or "").strip())
            for _, title, link, used in rows if title and str(used).strip() == "是"
        ]
        stamp = next((p.value for p in book.custom_doc_props if p.name == ISSUE_PROPERTY), "")
        return published, str(stamp)
    finally:
        book.close()


def link_key(url: str) -> tuple:
    parts = urlsplit(url.strip())
    host = (parts.hostname or "").removeprefix("www.")
    path = unquote(parts.path).rstrip("/")
    if host in ("zaobao.com", "zaobao.com.sg"):
        story = re.search(r"story\d{8}-(\d+)", path)
        if story:
            return "zaobao", story[1]
    if host == "scmp.com":
        article = re.search(r"/article/(\d+)", path)
        if article:
            return host, article[1]
    query = [(k, v) for k, v in parse_qsl(parts.query)
             if not k.lower().startswith("utm_") and k.lower() not in {"ref", "fbclid", "gclid"}]
    return host, path, tuple(sorted(query))


def title_key(title: str) -> str:
    return re.sub(r"[\W_]+", "", normalize("NFKC", title).casefold())


def check_topics(topics: list[tuple[str, str]], published: list[tuple[str, str]]) -> None:
    seen_titles = {title_key(t) for t, _ in published}
    seen_links = {link_key(link) for _, link in published if is_url(link)}
    for title, url in topics:
        if not title_key(title) or re.search(r"[\r\n]", title):
            raise SystemExit(f"选题标题须为一行有效文字：{title!r}")
        if not is_url(url) or not urlsplit(url).hostname or re.search(r'[\s"<>]', url):
            raise SystemExit(f"原文链接无效：{url}")
        if title_key(title) in seen_titles or link_key(url) in seen_links:
            raise SystemExit(f"与资源池已采用记录或本期其他选题重复，请换题：{title}")
        seen_titles.add(title_key(title))
        seen_links.add(link_key(url))


def read_draft(path: Path, supplied: Path | None) -> tuple[list[tuple[str, str]], list[str]]:
    data = json.loads(path.read_text(encoding="utf-8"))
    if supplied:
        topics = extract_topics(supplied)
        if "topics" in data and data["topics"] != [list(pair) for pair in topics]:
            raise SystemExit("选题 Word 和稿件中的标题、链接或顺序不一致")
    else:
        pairs = data.get("topics")
        if not isinstance(pairs, list) or len(pairs) != 6:
            raise SystemExit("请准备六组 topics，每组为 [标题, 原文链接]")
        topics = []
        for pair in pairs:
            if not isinstance(pair, list) or len(pair) != 2 or not all(isinstance(v, str) for v in pair):
                raise SystemExit("每条选题须包含标题和原文链接两个字符串")
            topics.append((clean_title(pair[0]), pair[1].strip()))

    body = data.get("paragraphs")
    if not isinstance(body, list) or len(body) != len(topics) or len(body) > len(CHINESE_NUMERALS):
        raise SystemExit("正文段数与选题数须一致")
    for i, paragraph in enumerate(body):
        if not isinstance(paragraph, str):
            raise SystemExit(f"第{i+1}段须为文字")
        text = paragraph.strip()
        if not text.startswith(CHINESE_NUMERALS[i] + "、"):
            raise SystemExit(f"第{i+1}段缺少中文序号")
        if re.search(r"[()（）\r\n]|https?://", text, re.I):
            raise SystemExit(f"第{i+1}段含括号、换行或网址，请修改")
        if (not re.match(r"^.、\d{1,2}月\d{1,2}日，据《[^《》]+》", text)
                or text.count("《") != text.count("》") or re.search(r"》转引(?!《)", text)):
            raise SystemExit(f"第{i+1}段请核对报道日期和媒体书名号")
        body[i] = text
    return topics, body


def build_topics(path: Path, target: date, topics: list[tuple[str, str]]) -> str:
    """Use the approved WPS field layout, including its visible URL and actual target."""
    doc = Document(ASSETS / "topics-template.docx")
    paragraphs = doc.paragraphs
    heading = f"{target.month}月{target.day}日国际舆情日报选题："
    doc.core_properties.title = heading.rstrip("：")
    for run, value in zip(paragraphs[0].runs, (f"{target.month}月", str(target.day), "日国际舆情日报选题：")):
        run.text = value
    # Older manually supplied lists can have a different number of items.
    for _ in range(6, len(topics)):
        for source in paragraphs[3:5]:
            doc.paragraphs[-1]._p.addnext(deepcopy(source._p))
    for extra in doc.paragraphs[1 + 2 * len(topics):]:
        remove_paragraph(extra)
    paragraphs = doc.paragraphs
    lines = [heading]
    for i, (title, url) in enumerate(topics, 1):
        numbered = f"{i}.{title}"
        label, link = paragraphs[2*i-1:2*i+1]
        label.runs[-1].text = title if i == 1 else numbered
        link._p.xpath(".//w:instrText")[0].text = f' HYPERLINK "{url}" '
        link._p.xpath(".//w:t")[0].text = url
        lines.extend((numbered, url))
    doc.save(path)
    check = Document(path)
    if [p.text for p in check.paragraphs] != lines or extract_topics(path) != topics:
        raise SystemExit("选题文档与群发文字不一致")
    fields = [field.text.strip() for field in check._element.xpath(".//w:instrText")]
    if fields != [f'HYPERLINK "{url}"' for _, url in topics]:
        raise SystemExit("选题文档超链接目标与显示网址不一致")
    return "\n".join(lines)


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

    from docx.enum.text import WD_TAB_ALIGNMENT
    from docx.shared import Pt

    header = doc.paragraphs[0]
    section = doc.sections[0]
    width = section.page_width - section.left_margin - section.right_margin
    tabs = header.paragraph_format.tab_stops
    tabs.clear_all()
    tabs.add_tab_stop(width - Pt(2), WD_TAB_ALIGNMENT.RIGHT)
    replace_paragraph_text(header, f"第{issue}期\t{year}年{month}月{day}日")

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
        f"-env:UserInstallation={(out_dir / 'lo-profile').resolve().as_uri()}",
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
        if any(ws.cell(row, col).value not in (None, "") for col in (2, 3, 4)):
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


def update_resource_pool(input_pool: Path, output_pool: Path, topics: list[tuple[str, str]],
                         target: date, issue: int) -> tuple[int, int]:
    from openpyxl.packaging.custom import StringProperty

    wb = load_workbook(input_pool)
    ws = wb.active
    last_row = find_last_data_row(ws)
    style_row = find_style_row(ws)
    last_serial = ws.cell(last_row, 1).value
    if not isinstance(last_serial, int):
        raise SystemExit(f"请核对资源池第{last_row}行序号：{last_serial!r}")

    for offset, (title, url) in enumerate(topics, start=1):
        row = last_row + offset
        serial = last_serial + offset
        reserved = ws.cell(row, 1).value
        if reserved not in (None, "", serial, str(serial)):
            raise SystemExit(f"资源池第{row}行预留序号与应填序号{serial}不一致")
        if any(ws.cell(row, c).value not in (None, "") for c in range(2, ws.max_column+1)):
            raise SystemExit(f"资源池第{row}行已有内容，请核查")
        copy_row_style(ws, style_row, row)
        ws.cell(row, 1).value = serial
        ws.cell(row, 2).value = title
        ws.cell(row, 3).value = url
        ws.cell(row, 3).hyperlink = url
        ws.cell(row, 4).value = "是"

    extend_auto_filter(ws)
    if ISSUE_PROPERTY in wb.custom_doc_props.names:
        del wb.custom_doc_props[ISSUE_PROPERTY]
    wb.custom_doc_props.append(StringProperty(name=ISSUE_PROPERTY, value=f"{target.isoformat()}/{issue}"))
    wb.save(output_pool)
    return last_row, last_serial


def validate_xlsx(path: Path, topics: list[tuple[str, str]], last_row: int,
                  last_serial: int, target: date, issue: int) -> None:
    with zipfile.ZipFile(path) as archive:
        bad = archive.testzip()
    if bad:
        raise SystemExit(f"XLSX zip validation failed at member: {bad}")
    book = load_workbook(path)
    if book.custom_doc_props[ISSUE_PROPERTY].value != f"{target.isoformat()}/{issue}":
        raise SystemExit("资源池期号记录与刊头不符")
    ws = book.active
    for i, (title, url) in enumerate(topics, 1):
        row = last_row + i
        values = [ws.cell(row, c).value for c in range(1, 5)]
        if values != [last_serial + i, title, url, "是"]:
            raise SystemExit(f"资源池第{row}行与选题不一致")
        link = ws.cell(row, 3).hyperlink
        if link is None or link.target != url:
            raise SystemExit(f"资源池第{row}行超链接错误")
    book.close()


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


def publish(files: list[Path], out_dir: Path) -> None:
    """Stage the full set before replacing files. Restore the prior set on a failed rerun."""
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out_dir) as name:
        staging = Path(name)
        backups = staging / "backups"
        backups.mkdir()
        for source in files:
            dest = out_dir / source.name
            shutil.copyfile(source, staging / source.name)
            if dest.exists():
                shutil.copy2(dest, backups / dest.name)
        changed = []
        try:
            for source in files:
                dest = out_dir / source.name
                (staging / source.name).replace(dest)
                changed.append(dest)
        except BaseException:
            for dest in reversed(changed):
                backup = backups / dest.name
                if backup.exists():
                    backup.replace(dest)
                else:
                    dest.unlink(missing_ok=True)
            raise


def main() -> None:
    args = parse_args()
    load_runtime_dependencies()
    target = report_date(args)
    published, stamp = read_pool(args.pool)
    issue, evidence = issue_for(args, target, stamp)
    summary = {"date": target.isoformat(), "issue": issue, "issue_source": evidence}
    if args.inspect_pool:
        summary["recent_published"] = published[-12:]
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return
    if issue is None:
        raise SystemExit(evidence + "。可传入 --previous-report 或 --previous-issue。")

    topics, body = read_draft(args.body_json, args.topics)
    check_topics(topics, published)
    label = f"{target.month}月{target.day}日国际舆情日报"
    out = args.out_dir or Path.home() / "Desktop" / label
    docx_name, pdf_name, pool_name = output_names(target.month, target.day)
    names = {"topics": label + "选题.docx", "docx": docx_name, "pdf": pdf_name, "pool": pool_name}
    inputs = {p.resolve() for p in (args.pool, args.topics, args.template) if p}
    if any((out / name).resolve() in inputs for name in names.values()):
        raise SystemExit("输出路径与输入重合，请改用独立的 --out-dir")

    with tempfile.TemporaryDirectory(prefix="international_daily_") as tmp_name:
        tmp = Path(tmp_name)
        staging = tmp / "ready"
        staging.mkdir()
        message = build_topics(staging / names["topics"], target, topics)
        plain = tmp / docx_name
        build_docx(args.template, plain, target.year, target.month, target.day, issue, body)
        pdf = convert_docx_to_pdf(plain, tmp)
        encrypt_pdf(pdf, staging / pdf_name, args.password)
        pages = validate_pdf_password_and_pages(staging / pdf_name, args.password)
        encrypt_docx(plain, staging / docx_name, args.password)
        validate_docx_password(staging / docx_name, args.password)
        for name in (docx_name, pdf_name):
            if read_header(staging / name, args.password) != (target, issue):
                raise SystemExit(f"{name} 刊头与目标日期或期号不一致")
        pool = staging / pool_name
        row, serial = update_resource_pool(args.pool, pool, topics, target, issue)
        validate_xlsx(pool, topics, row, serial, target, issue)
        if args.render_dir:
            render_pdf_if_requested(staging / pdf_name, args.password, args.render_dir)
            topic_pdf = convert_docx_to_pdf(staging / names["topics"], tmp)
            render_pdf_if_requested(topic_pdf, "", args.render_dir)
        publish([staging / name for name in names.values()], out)

    summary.update({
        "topics": len(topics), "pages": pages,
        "outputs": {key: str(out / name) for key, name in names.items()},
        "group_message": message,
    })
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
