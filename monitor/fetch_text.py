"""Fetch a page through the session proxy and print its visible text.

Usage: python3 -I monitor/fetch_text.py URL [max_chars]
"""
import html
import re
import subprocess
import sys

url = sys.argv[1]
limit = int(sys.argv[2]) if len(sys.argv) > 2 else 6000
raw = subprocess.run(
    ["curl", "-sS", "-L", "--max-time", "30", url],
    capture_output=True, text=True, errors="ignore",
)
if raw.returncode != 0:
    sys.exit(f"FETCH FAILED {url}: {raw.stderr.strip()}")
text = re.sub(r"(?s)<(script|style|noscript).*?</\1>", " ", raw.stdout)
text = re.sub(r"<[^>]+>", " ", text)
text = html.unescape(re.sub(r"\s+", " ", text)).strip()
print(text[:limit])
