import argparse
import csv
import html
import io
import re
import zipfile
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK, WD_PARAGRAPH_ALIGNMENT, WD_TAB_ALIGNMENT
from docx.shared import RGBColor
from docx.shared import Inches, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


TITLE_CITATION_RE = re.compile(r"\([^)]*\d[^)]*\)")
INSTALLMENT_RE = re.compile(r"^Pt(\d+)\s+(.+)$", re.IGNORECASE)
DITTO_MARK = '"'
SKIPPED_HEADINGS = {"Outline", "The Passage"}
BLOG_BASE_URL = "https://www.ezrabrand.com/p/"
DOC_TITLE = "Talmud & Tech blog index"
DOC_VERSION = "v1.0"
PART_ONLY_HEADING_RE = re.compile(r"^Part\s+\d+$", re.IGNORECASE)


class HeadingParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.headings = []
        self._level = None
        self._parts = []

    def handle_starttag(self, tag, attrs):
        if re.fullmatch(r"h[1-6]", tag.lower()):
            self._level = int(tag[1])
            self._parts = []

    def handle_endtag(self, tag):
        if self._level and tag.lower() == f"h{self._level}":
            text = clean_text("".join(self._parts))
            if text:
                self.headings.append((self._level, text))
            self._level = None
            self._parts = []

    def handle_data(self, data):
        if self._level:
            self._parts.append(data)


def clean_text(value):
    value = html.unescape(value or "")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def read_posts_csv(archive):
    with zipfile.ZipFile(archive) as zf:
        raw = zf.read("posts.csv").decode("utf-8-sig")
    return list(csv.DictReader(io.StringIO(raw)))


def read_headings(archive, post_id):
    path = f"posts/{post_id}.html"
    with zipfile.ZipFile(archive) as zf:
        raw = zf.read(path).decode("utf-8", "replace")
    parser = HeadingParser()
    parser.feed(raw)
    return parser.headings


def matching_posts(rows, limit, title_filter=True):
    published = [row for row in rows if row.get("is_published") == "true"]
    published.sort(key=lambda row: row.get("post_date", ""), reverse=True)
    if title_filter:
        matches = [
            row
            for row in published
            if TITLE_CITATION_RE.search(clean_text(row.get("title")))
        ]
    else:
        matches = published
    if limit is None:
        return matches
    return matches[:limit]


def write_markdown(posts, archive, output_path):
    lines = [
        "# Blog Post Outline Index",
        "",
        "Latest posts whose title contains a parenthetical citation.",
        "",
    ]
    for index, post in enumerate(posts, start=1):
        title = clean_text(post.get("title"))
        subtitle = clean_text(post.get("subtitle"))
        lines.append(f"## {index}. {title}")
        lines.append("")
        lines.append(f"- Date: {post.get('post_date', '')}")
        lines.append(f"- Post ID: `{post.get('post_id', '')}`")
        if subtitle:
            lines.append(f"- Subtitle: {subtitle}")
        lines.append("")

        headings = read_headings(archive, post["post_id"])
        if headings:
            for level, heading in headings:
                indent = "  " * max(level - 1, 0)
                lines.append(f"{indent}- H{level}: {heading}")
        else:
            lines.append("- No HTML headings found.")
        lines.append("")

    output_path.write_text("\n".join(lines), encoding="utf-8")


def write_csv(posts, archive, output_path):
    with output_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "post_date",
                "post_id",
                "title",
                "heading_level",
                "heading_text",
            ],
        )
        writer.writeheader()
        for post in posts:
            headings = read_headings(archive, post["post_id"])
            if not headings:
                writer.writerow(
                    {
                        "post_date": post.get("post_date", ""),
                        "post_id": post.get("post_id", ""),
                        "title": clean_text(post.get("title")),
                        "heading_level": "",
                        "heading_text": "",
                    }
                )
                continue
            for level, heading in headings:
                writer.writerow(
                    {
                        "post_date": post.get("post_date", ""),
                        "post_id": post.get("post_id", ""),
                        "title": clean_text(post.get("title")),
                        "heading_level": f"H{level}",
                        "heading_text": heading,
                    }
                )


def post_date_only(post_date):
    if not post_date:
        return None
    normalized = post_date.replace("Z", "+00:00")
    return datetime.fromisoformat(normalized).date()


def format_doc_date(date_value):
    if not date_value:
        return ""
    return date_value.strftime("%d-%b-%Y")


def post_url(post):
    post_id = clean_text(post.get("post_id", ""))
    if "." not in post_id:
        return ""
    return f"{BLOG_BASE_URL}{post_id.split('.', 1)[1]}"


def keep_heading(heading):
    return heading not in SKIPPED_HEADINGS and not PART_ONLY_HEADING_RE.fullmatch(heading)


def outline_rows(posts, archive):
    for post in posts:
        title = clean_text(post.get("title"))
        date_value = post_date_only(post.get("post_date", ""))
        headings = [
            (level, heading)
            for level, heading in read_headings(archive, post["post_id"])
            if 1 <= level <= 4 and keep_heading(heading)
        ]
        if not headings:
            yield [title, date_value, "", "", "", ""]
            continue
        for index, (level, heading) in enumerate(headings):
            title_value = title if index == 0 else DITTO_MARK
            date_cell = date_value if index == 0 else DITTO_MARK
            row = [title_value, date_cell, "", "", "", ""]
            row[level + 1] = heading
            yield row


def post_outlines(posts, archive):
    for post in posts:
        title = clean_text(post.get("title"))
        date_value = post_date_only(post.get("post_date", ""))
        headings = [
            (level, heading)
            for level, heading in read_headings(archive, post["post_id"])
            if 1 <= level <= 4 and keep_heading(heading)
        ]
        yield {
            "title": title,
            "date": date_value,
            "url": post_url(post),
            "headings": headings,
        }


def installment_info(title):
    match = INSTALLMENT_RE.match(title)
    if not match:
        return None, title
    return int(match.group(1)), clean_text(match.group(2))


def grouped_post_outlines(posts, archive):
    groups = []
    by_title = {}
    for post in post_outlines(posts, archive):
        if not post["headings"]:
            continue
        part_number, base_title = installment_info(post["title"])
        key = base_title.casefold()
        if key not in by_title:
            group = {
                "title": base_title,
                "latest_date": post["date"],
                "items": [],
            }
            by_title[key] = group
            groups.append(group)
        group = by_title[key]
        group["items"].append({**post, "part_number": part_number})
        if post["date"] and (not group["latest_date"] or post["date"] > group["latest_date"]):
            group["latest_date"] = post["date"]

    groups.sort(key=lambda group: group["latest_date"] or datetime.min.date(), reverse=True)
    for group in groups:
        group["items"].sort(
            key=lambda item: (
                item["part_number"] is None,
                item["part_number"] if item["part_number"] is not None else 0,
                item["date"] or datetime.min.date(),
            )
        )
    return [group for group in groups if group["items"]]


def write_xlsx(posts, archive, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Outline"
    ws.sheet_view.zoomScale = 80
    ws.freeze_panes = "A2"

    headers = ["title", "post date", "h1", "h2", "h3", "h4"]
    ws.append(headers)
    for row in outline_rows(posts, archive):
        ws.append(row)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    widths = [45.91, 13, 18.82, 20.63, 41.54, 13]
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if row[1].value != DITTO_MARK:
            row[1].number_format = "yyyy-mm-dd"

    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 32

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def add_hyperlink(paragraph, text, url, *, bold=False, italic=False, size=None):
    if not url:
        run = paragraph.add_run(text)
        run.font.name = "Calibri"
        run.bold = bold
        run.italic = italic
        if size:
            run.font.size = Pt(size)
        return run

    part = paragraph.part
    relationship_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relationship_id)
    new_run = OxmlElement("w:r")
    run_props = OxmlElement("w:rPr")

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    run_props.append(color)
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), "Calibri")
    fonts.set(qn("w:hAnsi"), "Calibri")
    run_props.append(fonts)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    run_props.append(underline)
    if bold:
        run_props.append(OxmlElement("w:b"))
    if italic:
        run_props.append(OxmlElement("w:i"))
    if size:
        font_size = OxmlElement("w:sz")
        font_size.set(qn("w:val"), str(int(size * 2)))
        run_props.append(font_size)

    new_run.append(run_props)
    text_element = OxmlElement("w:t")
    text_element.text = text
    new_run.append(text_element)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return None


def add_field(paragraph, instruction, placeholder=""):
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    for element in [begin, instr, separate]:
        run = OxmlElement("w:r")
        run.append(element)
        paragraph._p.append(run)

    if placeholder:
        paragraph.add_run(placeholder)

    run = OxmlElement("w:r")
    run.append(end)
    paragraph._p.append(run)


def add_document_header(document):
    section = document.sections[0]
    section.header_distance = Inches(0.15)
    header = section.header
    paragraph = header.paragraphs[0]
    paragraph.text = ""
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.0
    text_width = section.page_width - section.left_margin - section.right_margin
    center_position = int(text_width / 2)
    right_position = text_width
    paragraph.paragraph_format.tab_stops.add_tab_stop(
        center_position, WD_TAB_ALIGNMENT.CENTER
    )
    paragraph.paragraph_format.tab_stops.add_tab_stop(
        right_position, WD_TAB_ALIGNMENT.RIGHT
    )
    paragraph.add_run("\t")
    label = paragraph.add_run(DOC_TITLE)
    label.font.name = "Calibri"
    label.font.size = Pt(10)
    page_label = paragraph.add_run("\tp. ")
    page_label.font.name = "Calibri"
    page_label.font.size = Pt(10)
    add_field(paragraph, "PAGE", "1")


def add_table_of_contents(document):
    heading = document.add_paragraph(style="Heading 1")
    heading.paragraph_format.space_before = Pt(8)
    heading.paragraph_format.space_after = Pt(4)
    run = heading.add_run("Contents")
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(16)

    toc = document.add_paragraph()
    toc.paragraph_format.space_after = Pt(12)
    add_field(
        toc,
        r'TOC \o "1-2" \h \z \u',
        "Update fields in Word to populate the table of contents.",
    )


def write_docx(posts, archive, output_path):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    add_document_header(document)

    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(12)
    for style_name, size in [("Heading 1", 14), ("Heading 2", 12)]:
        style = styles[style_name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(0, 0, 0)

    title = document.add_paragraph()
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    title.paragraph_format.space_before = Pt(220)
    title.paragraph_format.space_after = Pt(0)
    title_run = title.add_run(DOC_TITLE)
    title_run.bold = True
    title_run.font.name = "Calibri"
    title_run.font.size = Pt(26)
    subtitle = document.add_paragraph()
    subtitle.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    subtitle.paragraph_format.space_before = Pt(8)
    subtitle.paragraph_format.space_after = Pt(0)
    subtitle_run = subtitle.add_run(f"{DOC_VERSION} - {format_doc_date(datetime.now().date())}")
    subtitle_run.font.name = "Calibri"
    subtitle_run.font.size = Pt(14)
    subtitle_run.italic = True
    subtitle.add_run().add_break(WD_BREAK.PAGE)

    add_table_of_contents(document)
    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    for index, group in enumerate(grouped_post_outlines(posts, archive), start=1):
        group_para = document.add_paragraph(style="Heading 1")
        group_para.paragraph_format.space_before = Pt(9 if index > 1 else 0)
        group_para.paragraph_format.space_after = Pt(3)
        group_para.paragraph_format.keep_with_next = True
        group_url = group["items"][-1].get("url", "")
        index_run = group_para.add_run(f"{index}. ")
        index_run.bold = True
        index_run.font.name = "Calibri"
        index_run.font.size = Pt(14)
        add_hyperlink(group_para, group["title"], group_url, bold=True, size=14)
        if group["latest_date"]:
            date_run = group_para.add_run(f" ({format_doc_date(group['latest_date'])})")
            date_run.font.name = "Calibri"
            date_run.font.size = Pt(12)
            date_run.italic = True
            date_run.font.color.rgb = RGBColor(0, 0, 0)

        multiple_parts = len(group["items"]) > 1 or group["items"][0]["part_number"] is not None
        for part_index, post in enumerate(group["items"], start=1):
            if multiple_parts:
                part_para = document.add_paragraph(style="Heading 2")
                part_para.paragraph_format.left_indent = Inches(0.22)
                part_para.paragraph_format.space_before = Pt(3 if part_index > 1 else 1)
                part_para.paragraph_format.space_after = Pt(1)
                part_para.paragraph_format.keep_with_next = True
                part_label = (
                    f"Part {post['part_number']}"
                    if post["part_number"] is not None
                    else "Standalone"
                )
                add_hyperlink(part_para, part_label, post.get("url", ""), bold=True, size=12)
                if post["date"]:
                    part_date = part_para.add_run(f" ({format_doc_date(post['date'])})")
                    part_date.font.name = "Calibri"
                    part_date.font.size = Pt(12)
                    part_date.italic = True
                    part_date.font.color.rgb = RGBColor(0, 0, 0)

            if not post["headings"]:
                continue

            counters = [0, 0, 0, 0]
            min_level = min(level for level, _text in post["headings"])
            for level, text in post["headings"]:
                outline_level = max(1, min(level - min_level + 1, 4))
                counters[outline_level - 1] += 1
                for reset_index in range(outline_level, len(counters)):
                    counters[reset_index] = 0
                prefix_parts = [str(index)]
                if multiple_parts:
                    prefix_parts.append(str(part_index))
                prefix_parts.extend(str(n) for n in counters[:outline_level] if n)
                number = ".".join(prefix_parts)

                para = document.add_paragraph()
                indent = 0.18 + (outline_level * 0.22)
                if multiple_parts:
                    indent += 0.16
                para.paragraph_format.left_indent = Inches(indent)
                para.paragraph_format.first_line_indent = Inches(-0.22)
                para.paragraph_format.space_before = Pt(0)
                para.paragraph_format.space_after = Pt(1.5)
                para.paragraph_format.line_spacing = 1.0

                run = para.add_run(f"{number}  {text}")
                run.font.name = "Calibri"
                run.font.size = Pt(12)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def main():
    parser = argparse.ArgumentParser(
        description="Create a title-and-heading outline index from a blog archive."
    )
    parser.add_argument("--archive", required=True, type=Path)
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Number of newest matching posts to include. Omit for all matching posts.",
    )
    parser.add_argument(
        "--no-title-filter",
        action="store_true",
        help="Include all published posts, not only titles with citation-like parentheses.",
    )
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--output-csv", type=Path)
    parser.add_argument("--output-xlsx", type=Path)
    parser.add_argument("--output-docx", type=Path)
    args = parser.parse_args()

    rows = read_posts_csv(args.archive)
    posts = matching_posts(rows, args.limit, title_filter=not args.no_title_filter)

    if not any([args.output_md, args.output_csv, args.output_xlsx, args.output_docx]):
        parser.error("At least one output path is required.")

    if args.output_md:
        args.output_md.parent.mkdir(parents=True, exist_ok=True)
        write_markdown(posts, args.archive, args.output_md)
    if args.output_csv:
        args.output_csv.parent.mkdir(parents=True, exist_ok=True)
        write_csv(posts, args.archive, args.output_csv)
    if args.output_xlsx:
        write_xlsx(posts, args.archive, args.output_xlsx)
    if args.output_docx:
        write_docx(posts, args.archive, args.output_docx)

    print(f"Matched posts: {len(posts)}")
    if args.output_md:
        print(f"Markdown: {args.output_md}")
    if args.output_csv:
        print(f"CSV: {args.output_csv}")
    if args.output_xlsx:
        print(f"Excel: {args.output_xlsx}")
    if args.output_docx:
        print(f"Word: {args.output_docx}")


if __name__ == "__main__":
    main()
