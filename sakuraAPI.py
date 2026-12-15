#!/usr/bin/env python3
"""
Pull the Sakura Group catalog from their internal endpoint and write it out
as JSON + Excel, either whole or for one category.

Run where there is internet access (e.g. your Hetzner box or laptop):
    pip install requests openpyxl
    python3 sakuraAPI.py                      # whole catalog
    python3 sakuraAPI.py --category fridges   # one category

--category takes the slug from the site's URLs
(https://sakura4group.com/products?category=fridges) or the Arabic category
name exactly as the API returns it (e.g. ثلاجات).

Produces:
    sakura_products.json / .xlsx   whole catalog
    sakura_<slug>.json / .xlsx     with --category

The JSON is the full-fidelity catalog (feed it to the Shopify sync); the
Excel file is a flattened, human-readable view.

Note: /api/products is Sakura's own internal endpoint (no auth). Use it only
with their OK, and expect fields to change without notice. It ignores
?category= and always returns everything, so filtering happens here.

Rate limit: at most --rate requests per minute to Sakura (default 60, i.e.
one per second, evenly spaced), across runs too: the time of the last
request is kept in .sakura_last_request next to this script, so back-to-back
runs (fridges, then coolers, ...) wait their turn. HTTP 429/5xx and network errors are
retried (--retries, default 3) with exponential backoff, honouring the
server's Retry-After; if it asks for more than 5 minutes, the run stops.
"""

import argparse
import json
import sys
import time
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib.parse import urljoin

import requests
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, Alignment

BASE = "https://sakura4group.com"
URL = f"{BASE}/api/products"

# URL slug -> category name in the API, as the site's own catalog filter
# maps them. Categories without a slug here can be passed by Arabic name.
CATEGORY_SLUGS = {
    "fridges": "ثلاجات",
    "coolers": "كولرات",
    "microwaves": "مايكروويفات",
    "dishwashers": "جلايات",
    "acs": "مكيفات",
}

EXCEL_CELL_MAX = 32767

# Rate limiting / retries
RATE_PER_MIN = 60.0        # max requests per minute to Sakura, across runs
RETRIES = 3                # extra attempts after a 429/5xx or network error
BACKOFF_BASE = 5.0         # first retry delay; doubles on each attempt
MAX_RETRY_WAIT = 300.0     # a longer Retry-After stops the run instead
RETRY_STATUSES = {429, 500, 502, 503, 504}
STATE_FILE = Path(__file__).resolve().with_name(".sakura_last_request")


class RateLimiter:
    """At most `per_minute` requests a minute, evenly spaced, within a run
    and across runs (the last request time is kept in `state_file`).
    per_minute=0 turns the limit off."""

    def __init__(self, per_minute=RATE_PER_MIN, state_file=STATE_FILE):
        self.interval = 60.0 / per_minute if per_minute else 0.0
        self.state_file = state_file
        self._last = 0.0           # fallback if the state file is unusable

    def _last_request(self):
        try:
            saved = float(self.state_file.read_text().strip())
        except (OSError, ValueError):
            saved = 0.0
        return max(saved, self._last)

    def wait(self):
        # min(): a clock set backwards must not mean an endless wait
        delay = min(self._last_request() + self.interval - time.time(),
                    self.interval)
        if delay > 0:
            print(f"Rate limit: waiting {delay:.1f}s before the next request",
                  file=sys.stderr, flush=True)
            time.sleep(delay)
        self._last = time.time()
        try:
            self.state_file.write_text(f"{self._last:.3f}")
        except OSError:
            pass


def retry_after_seconds(r):
    """Seconds the server asks us to wait (Retry-After), or None."""
    v = r.headers.get("Retry-After", "").strip()
    if not v:
        return None
    try:
        return max(0.0, float(v))
    except ValueError:
        pass
    try:
        return max(0.0, parsedate_to_datetime(v).timestamp() - time.time())
    except (TypeError, ValueError):
        return None


def polite_get(url, limiter, retries=RETRIES, **kw):
    """GET through the rate limiter. Retries 429/5xx and network errors with
    exponential backoff, honouring Retry-After."""
    for attempt in range(retries + 1):
        limiter.wait()
        try:
            r = requests.get(url, timeout=30, **kw)
        except (requests.ConnectionError, requests.Timeout) as e:
            if attempt == retries:
                raise
            delay, why = BACKOFF_BASE * 2 ** attempt, type(e).__name__
        else:
            if r.status_code not in RETRY_STATUSES or attempt == retries:
                r.raise_for_status()
                return r
            delay = retry_after_seconds(r)
            if delay is None:
                delay = BACKOFF_BASE * 2 ** attempt
            elif delay > MAX_RETRY_WAIT:
                raise requests.HTTPError(
                    f"{r.status_code}: server asked us to wait {delay:.0f}s; "
                    f"try again later", response=r)
            why = f"HTTP {r.status_code}"
        print(f"{why}; retrying in {delay:.0f}s "
              f"(attempt {attempt + 2} of {retries + 1})",
              file=sys.stderr, flush=True)
        time.sleep(delay)


def absolutize(u):
    """Turn a relative /products/... path into a full URL."""
    if isinstance(u, str) and u:
        return urljoin(BASE + "/", u)
    return u


def fetch(limiter, retries=RETRIES):
    r = polite_get(URL, limiter, retries,
                   headers={"Accept": "application/json"})
    products = r.json().get("products", [])

    for p in products:
        if isinstance(p.get("images"), list):
            p["images"] = [absolutize(x) for x in p["images"]]
        if p.get("coverImage"):
            p["coverImage"] = absolutize(p["coverImage"])
        if isinstance(p.get("variants"), list):
            for v in p["variants"]:
                if isinstance(v, dict) and "image" in v:
                    v["image"] = absolutize(v["image"])
    return products


def pick_category(products, wanted):
    """Keep products in one category. Returns (products, slug for filenames)."""
    key = wanted.strip()
    name = CATEGORY_SLUGS.get(key.lower(), key)
    slug = next((s for s, n in CATEGORY_SLUGS.items() if n == name),
                key.replace(" ", "_"))
    picked = [p for p in products
              if str(p.get("category") or "").strip() == name]
    if not picked:
        have = sorted({str(p.get("category") or "") for p in products})
        sys.exit(f"No products in category {wanted!r}.\n"
                 f"Slugs: {', '.join(CATEGORY_SLUGS)}\n"
                 f"Categories in the API: {', '.join(have)}")
    return picked, slug


def text(x):
    """One list item as text: strings as-is, anything else as JSON."""
    return x if isinstance(x, str) else json.dumps(x, ensure_ascii=False)


def cell(v):
    """Make a value safe for an Excel cell (openpyxl rejects lists/dicts)."""
    if v is None:
        return ""
    if isinstance(v, (list, dict)):
        v = json.dumps(v, ensure_ascii=False)
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)[:EXCEL_CELL_MAX]
    return v


def write_json(products, path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"products": products}, f, ensure_ascii=False, indent=2)


CORE_COLS = ["model", "name", "brand", "category", "price", "available",
             "newArrival", "subtitle"]
LIST_COLS = ["coverImage", "images", "variants", "specs"]


def scalar_columns(products):
    """Core columns first, then any extra keys that show up on some products."""
    cols = list(CORE_COLS)
    for p in products:
        cols.extend(k for k in p if k not in cols and k not in LIST_COLS)
    return cols


def variant_text(v):
    if isinstance(v, dict):
        return f'{v.get("color", "")}: {v.get("image", "")}'
    return text(v)


def xlsx_row(p, cols):
    row = [p.get(h, "") for h in cols]
    row.extend([
        p.get("coverImage", ""),
        "\n".join(text(x) for x in p.get("images") or []),
        "\n".join(variant_text(v) for v in p.get("variants") or []),
        "\n".join(text(x) for x in p.get("specs") or []),
    ])
    return [cell(v) for v in row]


def longest_line(col):
    return max((len(line) for c in col if c.value not in (None, "")
                for line in str(c.value).split("\n")), default=10)


def write_xlsx(products, path):
    cols = scalar_columns(products)

    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    ws.append(cols + LIST_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for p in products:
        ws.append(xlsx_row(p, cols))

    for col in ws.columns:
        width = min(max(longest_line(col) + 2, 12), 60)
        ws.column_dimensions[col[0].column_letter].width = width
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.alignment = Alignment(vertical="top", wrap_text=True)

    wb.save(path)


def main():
    # Arabic text in messages must not crash a cp1252 Windows console/pipe.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")

    ap = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0])
    ap.add_argument("--category", "-c",
                    help="slug (e.g. fridges) or Arabic category name")
    ap.add_argument("--rate", type=float, default=RATE_PER_MIN,
                    metavar="PER_MIN",
                    help=f"max requests per minute to Sakura, across runs "
                         f"(default {RATE_PER_MIN:.0f}; 0 disables)")
    ap.add_argument("--retries", type=int, default=RETRIES,
                    help=f"retries on 429/5xx/network errors "
                         f"(default {RETRIES})")
    args = ap.parse_args()
    if args.rate < 0 or args.retries < 0:
        ap.error("--rate and --retries must not be negative")

    products = fetch(RateLimiter(args.rate), args.retries)
    stem = "sakura_products"
    if args.category:
        products, slug = pick_category(products, args.category)
        stem = f"sakura_{slug}"

    write_json(products, f"{stem}.json")
    write_xlsx(products, f"{stem}.xlsx")
    brands = sorted({str(p.get("brand") or "") for p in products})
    cats = sorted({str(p.get("category") or "") for p in products})
    print(f"Pulled {len(products)} products")
    print(f"Brands: {', '.join(brands)}")
    print(f"Categories: {len(cats)}")
    print(f"Wrote {stem}.json and {stem}.xlsx")


if __name__ == "__main__":
    try:
        main()
    except requests.HTTPError as e:
        sys.exit(f"HTTP error: {e}")
    except requests.RequestException as e:
        sys.exit(f"Network error: {e}")
