"""Fetch the source documents listed in data/sources.csv into raw/ and check their SHA-256.

about.rogers.com/robots.txt asks for 600 seconds between automated requests, so a full
download takes hours. Files already in raw/ with the right checksum are skipped.
A row with an empty sha256 is new: the script prints the hash to paste into the CSV.
"""
import csv
import hashlib
import sys
import time
import urllib.request
from pathlib import Path
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parent.parent
DELAY = {"about.rogers.com": 600}
DEFAULT_DELAY = 10


def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main():
    last, bad = {}, 0
    with open(ROOT / "data" / "sources.csv", newline="", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))
    for row in rows:
        path = ROOT / "raw" / row["file"]
        if not path.exists():
            host = urlsplit(row["url"]).netloc
            wait = last.get(host, 0) + DELAY.get(host, DEFAULT_DELAY) - time.time()
            time.sleep(max(0, wait))
            request = urllib.request.Request(row["url"], headers={"User-Agent": "deal-receipt-research/1.0"})
            try:
                body = urllib.request.urlopen(request, timeout=120).read()
            except OSError as error:
                print(f"FAILED {row['doc_id']}: {error}", flush=True)
                bad += 1
                continue
            finally:
                last[host] = time.time()
            path.parent.mkdir(exist_ok=True)
            path.write_bytes(body)
        digest = sha256(path)
        if not row["sha256"]:
            print(f"NEW {row['doc_id']} {digest} {path.stat().st_size}", flush=True)
        elif digest != row["sha256"]:
            print(f"CHANGED {row['doc_id']}: expected {row['sha256']}, got {digest}", flush=True)
            bad += 1
        else:
            print(f"ok {row['doc_id']}", flush=True)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
