#!/usr/bin/env python3
"""
NYT Article Pipeline
--------------------
Parses a NYT article and optional comments HTML, writes .docx files,
and appends a row to tracker.xlsx.

Usage:
    python nyt_pipeline.py article.html
    python nyt_pipeline.py article.html comments.html

Output files are saved to an 'output/' folder in the same directory.

Requirements:
    pip install beautifulsoup4 openpyxl
    npm install -g docx
"""

import sys
import os
import re
import json
import subprocess
import datetime
from pathlib import Path
from bs4 import BeautifulSoup


# ─────────────────────────────────────────────
# PARSING
# ─────────────────────────────────────────────

def parse_article(html: str) -> dict:
    soup = BeautifulSoup(html, "html.parser")

    # Title
    title = ""
    title_tag = soup.find("h1")
    if title_tag:
        title = title_tag.get_text(strip=True)

    # Date
    date = ""
    time_tag = soup.find("time")
    if time_tag:
        date = time_tag.get("datetime", "") or time_tag.get_text(strip=True)
    # Format nicely if ISO format
    if date and "T" in date:
        try:
            dt = datetime.datetime.fromisoformat(date.replace("Z", "+00:00"))
            date = dt.strftime("%B %d, %Y")
        except Exception:
            pass

    # Authors — multiple fallback strategies for different NYT layouts
    authors = []

    def add_author(text):
        text = text.strip()
        # Skip noise: very short, all-caps labels, or reporting notes
        if text and len(text) > 2 and text not in authors and "Reporting from" not in text and text != "By":
            authors.append(text)

    # Method 1: data-testid="byline"
    byline = soup.find(attrs={"data-testid": "byline"})
    if byline:
        for tag in byline.find_all(["a", "span"]):
            add_author(tag.get_text(strip=True))

    # Method 2: byline-container div with last-byline anchor (newer layout)
    if not authors:
        container = soup.find(class_=lambda c: c and "byline-container" in (" ".join(c) if isinstance(c, list) else c))
        if container:
            for tag in container.find_all("a"):
                add_author(tag.get_text(strip=True))

    # Method 3: last-byline class directly
    if not authors:
        for tag in soup.find_all(class_=lambda c: c and "last-byline" in (" ".join(c) if isinstance(c, list) else c)):
            add_author(tag.get_text(strip=True))

    # Method 4: rel="author"
    if not authors:
        for tag in soup.find_all(rel="author"):
            add_author(tag.get_text(strip=True))

    # Body paragraphs
    paragraphs = []
    article_body = soup.find(attrs={"data-testid": "article-body"})
    if not article_body:
        for selector in [
            {"name": "article"},
            {"attrs": {"itemprop": "articleBody"}},
        ]:
            if "name" in selector:
                article_body = soup.find(selector["name"])
            else:
                article_body = soup.find(**selector)
            if article_body:
                break

    if article_body:
        for p in article_body.find_all("p"):
            text = p.get_text(strip=True)
            if text and len(text) > 20:
                paragraphs.append(text)
    else:
        for p in soup.find_all("p"):
            text = p.get_text(strip=True)
            if text and len(text) > 40:
                paragraphs.append(text)

    return {
        "title": title,
        "date": date,
        "authors": authors,
        "paragraphs": paragraphs,
    }


def parse_comments(html: str) -> list:
    soup = BeautifulSoup(html, "html.parser")

    def parse_container(container, is_reply):
        name_el = container.find(class_="css-xrhnuy")
        name = name_el.get_text(strip=True) if name_el else "Unknown"

        label_el = container.find("a", class_="css-1dv1kvn")
        date = ""
        if label_el:
            aria = label_el.get("aria-label", "")
            if " commented " in aria:
                date = aria.split(" commented ")[-1].strip()

        location = ""
        subtitle = container.find(attrs={"data-testid": "user-header-subtitle"})
        if subtitle:
            spans = subtitle.find_all("span", recursive=False)
            if spans:
                loc_text = spans[0].get_text(strip=True).rstrip("·").strip()
                if loc_text:
                    location = loc_text

        content_el = container.find("p", class_="css-l9b0xo")
        content = content_el.get_text(strip=True) if content_el else ""
        if not content:
            return None

        return {
            "name": name,
            "location": location,
            "date": date,
            "content": content,
            "is_reply": is_reply,
            "replies": [],
        }

    comments = []
    for container in soup.find_all("div", attrs={"data-testid": "comment-container"}):
        c = parse_container(container, False)
        if not c:
            continue
        for reply_el in container.find_all("div", attrs={"data-testid": "reply-comment-container"}):
            r = parse_container(reply_el, True)
            if r:
                c["replies"].append(r)
        comments.append(c)

    return comments


# ─────────────────────────────────────────────
# SLUG / FILENAME
# ─────────────────────────────────────────────

def make_slug(title: str, authors: list) -> str:
    """Generate a short readable filename slug from author + title."""
    # Get last name of first author
    author_slug = ""
    if authors:
        first_author = authors[0]
        # Strip common prefixes like "By "
        first_author = re.sub(r"^[Bb]y\s+", "", first_author).strip()
        last_name = first_author.split()[-1] if first_author else ""
        author_slug = re.sub(r"[^a-z0-9]", "", last_name.lower())

    # First 5 meaningful words of title
    stop_words = {"a", "an", "the", "and", "or", "but", "in", "on", "at",
                  "to", "for", "of", "with", "by", "so", "they"}
    words = re.sub(r"[^a-zA-Z0-9\s]", "", title).split()
    meaningful = [w.lower() for w in words if w.lower() not in stop_words][:5]
    title_slug = "-".join(meaningful)

    if author_slug:
        return f"{author_slug}-{title_slug}"
    return title_slug


# ─────────────────────────────────────────────
# DOCX GENERATION (via Node.js)
# ─────────────────────────────────────────────

def write_article_doc(article: dict, output_path: str):
    """Generate article .docx via Node.js docx library."""

    title = article["title"] or "Untitled Article"
    date = article["date"] or ""
    authors = article["authors"]

    if authors:
        clean = [re.sub(r"^[Bb]y\s+", "", a).strip() for a in authors]
        if len(clean) == 1:
            byline = f"By {clean[0]}"
        elif len(clean) == 2:
            byline = f"By {clean[0]} & {clean[1]}"
        else:
            byline = f"By {', '.join(clean[:-1])} & {clean[-1]}"
    else:
        byline = ""

    meta_line = f"{byline}  ·  {date}" if byline and date else byline or date

    # Escape for JSON embedding
    def esc(s):
        return json.dumps(s)

    paragraphs_js = "\n".join(
        f"    new Paragraph({{ children: [new TextRun({{ text: {esc(p)}, size: 24, font: 'Arial' }})] , spacing: {{ after: 160 }} }}),"
        for p in article["paragraphs"]
    )

    js = f"""
const {{ Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, BorderStyle }} = require('docx');
const fs = require('fs');

const doc = new Document({{
  styles: {{
    default: {{ document: {{ run: {{ font: 'Arial', size: 24 }} }} }},
    paragraphStyles: [
      {{ id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: {{ size: 36, bold: true, font: 'Arial', color: '111111' }},
        paragraph: {{ spacing: {{ before: 0, after: 200 }}, outlineLevel: 0 }} }},
    ]
  }},
  sections: [{{
    properties: {{
      page: {{
        size: {{ width: 12240, height: 15840 }},
        margin: {{ top: 1440, right: 1440, bottom: 1440, left: 1440 }}
      }}
    }},
    children: [
      new Paragraph({{
        heading: HeadingLevel.HEADING_1,
        children: [ new TextRun({{ text: {esc(title)}, bold: true, font: 'Arial', size: 36 }}) ]
      }}),
      new Paragraph({{
        children: [ new TextRun({{ text: {esc(meta_line)}, size: 20, font: 'Arial', color: '555555', italics: true }}) ],
        spacing: {{ after: 400 }},
        border: {{ bottom: {{ style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC', space: 8 }} }}
      }}),
      new Paragraph({{ children: [], spacing: {{ after: 200 }} }}),
      {paragraphs_js}
    ]
  }}]
}});

Packer.toBuffer(doc).then(buf => {{
  fs.writeFileSync({esc(output_path)}, buf);
  console.log('OK');
}});
"""

    _run_node(js, output_path)


def write_comments_doc(article: dict, comments: list, output_path: str):
    """Generate comments .docx via Node.js docx library."""

    title = article["title"] or "Untitled Article"
    date = article["date"] or ""
    total = sum(1 + len(c["replies"]) for c in comments)

    def esc(s):
        return json.dumps(s)

    def comment_block(c, is_reply=False):
        indent = "    " if is_reply else ""
        loc = f" · {c['location']}" if c["location"] else ""
        header = f"{c['name']}{loc}  —  {c['date']}"
        arrow = "↳ " if is_reply else ""
        lines = []
        # Header paragraph
        header_size = 20 if is_reply else 22
        header_indent = 720 if is_reply else 0
        lines.append(f"""
      new Paragraph({{
        children: [ new TextRun({{ text: {esc(arrow + header)}, bold: true, size: {header_size}, font: 'Arial', color: '333333' }}) ],
        spacing: {{ before: {320 if not is_reply else 160}, after: 80 }},
        indent: {{ left: {header_indent} }}
      }}),""")
        # Content paragraph
        lines.append(f"""
      new Paragraph({{
        children: [ new TextRun({{ text: {esc(c['content'])}, size: 22, font: 'Arial' }}) ],
        spacing: {{ after: 80 }},
        indent: {{ left: {header_indent} }}
      }}),""")
        return "".join(lines)

    children_js_parts = []
    # Doc header
    children_js_parts.append(f"""
      new Paragraph({{
        heading: HeadingLevel.HEADING_1,
        children: [ new TextRun({{ text: {esc('Comments: ' + title)}, bold: true, font: 'Arial', size: 32 }}) ]
      }}),
      new Paragraph({{
        children: [ new TextRun({{ text: {esc(f'{total} comments  ·  {date}')}, size: 20, font: 'Arial', color: '555555', italics: true }}) ],
        spacing: {{ after: 400 }},
        border: {{ bottom: {{ style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC', space: 8 }} }}
      }}),
      new Paragraph({{ children: [], spacing: {{ after: 160 }} }}),""")

    for c in comments:
        children_js_parts.append(comment_block(c, is_reply=False))
        for r in c["replies"]:
            children_js_parts.append(comment_block(r, is_reply=True))
        # Divider between top-level comments
        children_js_parts.append("""
      new Paragraph({
        children: [],
        spacing: { after: 80 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: 'EEEEEE', space: 4 } }
      }),""")

    js = f"""
const {{ Document, Packer, Paragraph, TextRun, HeadingLevel, BorderStyle }} = require('docx');
const fs = require('fs');

const doc = new Document({{
  styles: {{
    default: {{ document: {{ run: {{ font: 'Arial', size: 22 }} }} }},
    paragraphStyles: [
      {{ id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: {{ size: 32, bold: true, font: 'Arial', color: '111111' }},
        paragraph: {{ spacing: {{ before: 0, after: 200 }}, outlineLevel: 0 }} }},
    ]
  }},
  sections: [{{
    properties: {{
      page: {{
        size: {{ width: 12240, height: 15840 }},
        margin: {{ top: 1440, right: 1440, bottom: 1440, left: 1440 }}
      }}
    }},
    children: [
      {''.join(children_js_parts)}
    ]
  }}]
}});

Packer.toBuffer(doc).then(buf => {{
  fs.writeFileSync({esc(output_path)}, buf);
  console.log('OK');
}});
"""

    _run_node(js, output_path)


def _run_node(js_code: str, output_path: str):
    """Write JS to temp file and execute with Node."""
    tmp = "/tmp/nyt_docx_gen.js"
    with open(tmp, "w") as f:
        f.write(js_code)
    result = subprocess.run(["node", tmp], capture_output=True, text=True)
    if result.returncode != 0 or not os.path.exists(output_path):
        print(f"  [ERROR] Node.js docx generation failed:")
        print(result.stderr[:500])
        sys.exit(1)


# ─────────────────────────────────────────────
# EXCEL TRACKER
# ─────────────────────────────────────────────

def update_tracker(tracker_path: str, article: dict, slug: str,
                   comment_count: int, has_comments: bool):
    """Append a row to tracker.xlsx, creating it if needed."""
    import openpyxl

    headers = [
        "Title", "Author(s)", "Article Date", "Date Processed",
        "Comment Count", "Article Doc Link", "Comments Doc Link", "Slug"
    ]

    if os.path.exists(tracker_path):
        wb = openpyxl.load_workbook(tracker_path)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Articles"

        # Header row styling
        from openpyxl.styles import Font, PatternFill, Alignment
        header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
        header_fill = PatternFill("solid", fgColor="2E4057")

        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # Column widths
        widths = [55, 30, 18, 18, 14, 35, 35, 35]
        for col, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w
        ws.row_dimensions[1].height = 22

    authors_str = ", ".join(
        re.sub(r"^[Bb]y\s+", "", a).strip() for a in article["authors"]
    ) if article["authors"] else "Unknown"

    today = datetime.date.today().strftime("%B %d, %Y")

    row = [
        article["title"] or "Untitled",
        authors_str,
        article["date"] or "",
        today,
        comment_count if has_comments else 0,
        "[paste article doc link]",
        "[paste comments doc link]" if has_comments else "—",
        slug,
    ]

    ws.append(row)

    # Style the new data row
    from openpyxl.styles import Font, Alignment, PatternFill
    last_row = ws.max_row
    row_fill = PatternFill("solid", fgColor="F7F9FC") if last_row % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=last_row, column=col)
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.fill = row_fill
    ws.row_dimensions[last_row].height = 18

    wb.save(tracker_path)


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

def main():
    if len(sys.argv) < 2:
        print("\nUsage:")
        print("  python nyt_pipeline.py article.html")
        print("  python nyt_pipeline.py article.html comments.html\n")
        sys.exit(1)

    article_path = sys.argv[1]
    comments_path = sys.argv[2] if len(sys.argv) > 2 else None

    # Output folder alongside this script (not the input files)
    script_dir = Path(__file__).parent
    output_dir = script_dir / "output"
    output_dir.mkdir(exist_ok=True)
    tracker_path = str(script_dir / "tracker.xlsx")

    # ── Parse article ──
    print(f"\n→ Parsing article: {article_path}")
    with open(article_path, "r", encoding="utf-8") as f:
        article_html = f.read()
    article = parse_article(article_html)

    if not article["title"]:
        article["title"] = input("  Title not detected. Enter article title: ").strip()
    if not article["authors"]:
        name = input("  Author not detected. Enter author name (or press Enter to skip): ").strip()
        if name:
            article["authors"] = [name]

    print(f"  Title:   {article['title']}")
    print(f"  Author:  {', '.join(article['authors']) if article['authors'] else 'Unknown'}")
    print(f"  Date:    {article['date']}")
    print(f"  Paragraphs: {len(article['paragraphs'])}")

    # ── Parse comments ──
    comments = []
    has_comments = False
    if comments_path:
        print(f"\n→ Parsing comments: {comments_path}")
        with open(comments_path, "r", encoding="utf-8") as f:
            comments_html = f.read()
        comments = parse_comments(comments_html)
        has_comments = True
        total = sum(1 + len(c["replies"]) for c in comments)
        print(f"  {len(comments)} top-level comments, {total} total with replies")
    else:
        print("\n  No comments file provided — skipping comments doc.")

    # ── Build slug and file paths ──
    slug = make_slug(article["title"], article["authors"])
    article_doc_path = str(output_dir / f"{slug}.docx")
    comments_doc_path = str(output_dir / f"{slug}-comments.docx")

    # ── Write article doc ──
    print(f"\n→ Writing article doc: {slug}.docx")
    write_article_doc(article, article_doc_path)
    print(f"  Saved: {article_doc_path}")

    # ── Write comments doc ──
    if has_comments:
        print(f"\n→ Writing comments doc: {slug}-comments.docx")
        write_comments_doc(article, comments, comments_doc_path)
        print(f"  Saved: {comments_doc_path}")

    # ── Update tracker ──
    total_comments = sum(1 + len(c["replies"]) for c in comments) if has_comments else 0
    print(f"\n→ Updating tracker: tracker.xlsx")
    update_tracker(tracker_path, article, slug, total_comments, has_comments)
    print(f"  Saved: {tracker_path}")

    # ── Done ──
    print(f"""
✓ Done!

  Files written to: {output_dir}/
    • {slug}.docx
    {"• " + slug + "-comments.docx" if has_comments else ""}

  Tracker updated: tracker.xlsx

  Next steps:
    1. Drag both .docx files into Google Drive
    2. Copy their links
    3. Paste into the tracker row (columns F & G)
""")


if __name__ == "__main__":
    main()