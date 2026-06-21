"""
Extract scenario title + summary block from a SimCenter scenario .docx.

Logic:
- Walk the document body in order (paragraphs + tables).
- "Title" = the quoted text after the line containing "שם התרחיש" (the
  Hebrew gershayim quote marks ״...״, falling back to straight quotes).
- "Summary" = every paragraph from the line containing "תקציר למשתתפ"
  up to (but not including) the first table in the document. Nothing in
  that range is trimmed - all the surrounding context ("מטרת הסימולציה",
  "לפני הסימולציה", "לרשותך X דקות" etc.) is kept as part of the summary.
"""

import re
import sys
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn


TITLE_MARKER = "שם התרחיש"
SUMMARY_MARKER = "תקציר למשתתפ"

# Hebrew gershayim quotes (״ ״) primarily, fall back to straight/curly quotes
QUOTE_PATTERN = re.compile(r'[\u05F4"\u201C\u201D\u05f3\']\s*(.+?)\s*[\u05F4"\u201C\u201D\u05f3\']')


def iter_body_blocks(document):
    """Yield ('p', Paragraph) or ('tbl', Table) for each top-level body element, in order."""
    parent_elm = document.element.body
    for child in parent_elm.iterchildren():
        if child.tag == qn('w:p'):
            yield ('p', Paragraph(child, document))
        elif child.tag == qn('w:tbl'):
            yield ('tbl', Table(child, document))


def extract_quoted_title(text):
    """Pull the text between the first pair of quote-like characters."""
    m = QUOTE_PATTERN.search(text)
    if m:
        return m.group(1).strip()
    # Fallback: take whatever comes after the marker and a colon
    parts = text.split(':', 1)
    if len(parts) == 2:
        return parts[1].strip().strip('"\u05F4\u201C\u201D')
    return text.strip()


def extract_scenario(docx_path):
    document = docx.Document(docx_path)

    title = None
    summary_lines = []
    in_summary = False

    for kind, block in iter_body_blocks(document):
        if kind == 'tbl':
            # Stop as soon as we hit the first table
            break

        text = block.text.strip()

        if title is None and TITLE_MARKER in text:
            title = extract_quoted_title(text)
            continue

        if not in_summary and SUMMARY_MARKER in text:
            in_summary = True
            continue  # skip the marker line — it just repeats the title

        if in_summary:
            summary_lines.append(text)  # keep empty lines too (paragraph breaks)

    # Trim leading/trailing empty paragraphs but keep internal blank lines
    while summary_lines and summary_lines[0] == "":
        summary_lines.pop(0)
    while summary_lines and summary_lines[-1] == "":
        summary_lines.pop()

    summary = "\n".join(summary_lines)

    return {"title": title, "summary": summary}


if __name__ == "__main__":
    for path in sys.argv[1:]:
        result = extract_scenario(path)
        print("=" * 60)
        print("FILE   :", path)
        print("TITLE  :", result["title"])
        print("SUMMARY:")
        print(result["summary"])
        print()
