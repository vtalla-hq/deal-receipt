"""Check that every fact's printed figure appears on the page it cites. Needs raw/ (see download.py)."""
import csv
import re
import sys
from pathlib import Path

import pymupdf

ROOT = Path(__file__).resolve().parent.parent


def clean(text):
    text = text.replace("\ufffd", "–").replace("−", "–").replace("—", "–")
    return re.sub(r"\s+", " ", text)


def page_text(path, page):
    if path.suffix == ".pdf":
        with pymupdf.open(path) as pdf:
            return clean(pdf[page - 1].get_text())
    html = path.read_text(encoding="utf-8")
    html = re.sub(r"(?s)<(script|style).*?</\1>", " ", html)
    html = re.sub(r"<[^>]+>", " ", html)
    return clean(html.replace("&nbsp;", " ").replace("&#8217;", "'").replace("&amp;", "&"))


def printed_on(text, figure):
    # Digit boundaries, so "40" is not found inside "2,400".
    return re.search(r"(?<![\d.,])" + re.escape(figure) + r"(?![\d]|[.,]\d)", text) is not None


def main():
    with open(ROOT / "data" / "sources.csv", newline="", encoding="utf-8") as f:
        files = {row["doc_id"]: ROOT / "raw" / row["file"] for row in csv.DictReader(f)}
    pages, checked, missing = {}, 0, []
    for name in sorted((ROOT / "data").glob("facts_*.csv")):
        with open(name, newline="", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                key = (row["doc_id"], int(row["pdf_page"]))
                if key not in pages:
                    pages[key] = page_text(files[key[0]], key[1])
                checked += 1
                if not printed_on(pages[key], row["printed_as"]):
                    missing.append(f"{row['entity']} {row['line']} {row['period']}: {row['printed_as']} not on {key}")
    print("\n".join(missing))
    print(f"{checked} facts checked on {len(pages)} pages, {len(missing)} not found")
    return 1 if missing or not checked else 0


if __name__ == "__main__":
    sys.exit(main())
