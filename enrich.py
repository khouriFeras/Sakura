"""Client for the unified-product-system ``/api/run`` pipeline.

The same workflow the Translate & Tag web UI drives: one pass that rewrites the
title into Arabic, composes an Arabic description block, writes the SEO fields
and a URL handle, and tags the product against a taxonomy.

It is an asynchronous job -- upload an xlsx, poll, download the result once --
so the shape here is upload/poll/collect rather than a single request.

Same client as the ikeah sync, with two differences: a translation the pipeline
reports as failed is dropped instead of becoming product copy, and tags the
tagger was not confident about are kept apart (``review_tags``).

**The title goes in as English, Arabic comes out.** Sakura names products by bare
model code, so sync.py composes the title; the specs are already Arabic.

Joining results back to products:

* The pipeline returns no id of its own, and its ``SKU`` column is printed into
  the generated description (``<strong>SKU:</strong> ...``), so that column has
  to hold the value a shopper should see and cannot double as a join key.
* Translation reads only the title, description, sku and brand columns and
  rebuilds the sheet from a copy, so any *extra* column survives untouched. A
  ``_ref`` column carrying the supplier SKU therefore makes it through the whole
  pipeline and is joined on explicitly. Row order happens to be preserved, but
  it is not relied on -- positional joins are how one product's copy ends up on
  another.

This runs before the product exists in Shopify, so a product is created already
carrying its generated copy. One that could not be enriched is not created.
"""
import io
import json
import os
import time
import urllib.error
import urllib.request
import uuid

try:
    from openpyxl import Workbook, load_workbook
except ImportError:  # reported by the caller, not raised here
    Workbook = load_workbook = None

# Column names the pipeline expects on the way in. TITLE_COL and DESC_COL are
# also what it overwrites on the way out.
TITLE_COL = "Title"
DESC_COL = "Body (HTML)"
SKU_COL = "SKU"
BRAND_COL = "Brand"
REF_COL = "_ref"
REVIEW_COL = "Suggested Tags (Needs Review)"

# What the pipeline writes into the description when its translation call failed.
FAILED_TEXT = "تعذر المعالجة"

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class EnrichError(RuntimeError):
    pass


class Enrichment:
    """One product's generated copy, ready to build a Shopify product from."""

    __slots__ = ("ref", "title", "body_html", "seo_title", "seo_description", "handle", "tags",
                 "review_tags")

    def __init__(self, ref, title="", body_html="", seo_title="", seo_description="",
                 handle="", tags=None, review_tags=""):
        self.ref = ref
        self.title = title
        self.body_html = body_html
        self.seo_title = seo_title
        self.seo_description = seo_description
        self.handle = handle
        self.tags = tags or []
        self.review_tags = review_tags


def clean(value):
    return " ".join(str(value if value is not None else "").split())


def split_tags(raw):
    """The pipeline returns every level of the path as one comma-separated string.

    "toys,games,board-games,strategy" becomes four tags, so a shopper filtering
    on a parent category still matches the product.
    """
    if not raw:
        return []
    seen, out = set(), []
    for part in str(raw).split(","):
        tag = part.strip()
        if tag and tag not in seen:
            seen.add(tag)
            out.append(tag)
    return out


def _multipart(fields, filename, content):
    """Encode one file plus form fields as multipart/form-data."""
    boundary = "----sakura" + uuid.uuid4().hex
    body = bytearray()
    for name, value in fields.items():
        if value is None or value == "":
            continue
        body += ("--" + boundary + "\r\n").encode()
        body += ('Content-Disposition: form-data; name="' + name + '"\r\n\r\n').encode()
        body += (str(value) + "\r\n").encode("utf-8")
    body += ("--" + boundary + "\r\n").encode()
    body += ('Content-Disposition: form-data; name="file"; filename="' + filename + '"\r\n').encode()
    body += ("Content-Type: " + XLSX_MIME + "\r\n\r\n").encode()
    body += content + b"\r\n"
    body += ("--" + boundary + "--\r\n").encode()
    return bytes(body), "multipart/form-data; boundary=" + boundary


def build_sheet(rows, header):
    """Rows of dicts -> xlsx bytes, columns in ``header`` order."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(list(header))
    for row in rows:
        sheet.append([row.get(column, "") for column in header])
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def read_sheet(content):
    """xlsx bytes -> list of dicts keyed by the header row."""
    workbook = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    rows = workbook.active.iter_rows(values_only=True)
    header = [clean(cell) for cell in next(rows, ()) or ()]
    return [dict(zip(header, row)) for row in rows]


class EnrichClient:
    def __init__(self, base_url="", api_key="", taxonomy="full_taxonomy_v4", glossary="",
                 brand_col=BRAND_COL, include_brand=True, batch_size=50, timeout=600,
                 poll_seconds=10, job_timeout=3600, failed_tag="productsystem_failed"):
        self.base_url = (base_url or "").rstrip("/")
        self.api_key = api_key or ""
        self.taxonomy = taxonomy
        self.glossary = glossary
        self.brand_col = brand_col
        self.include_brand = include_brand
        self.batch_size = max(1, int(batch_size))
        self.timeout = int(timeout)
        self.poll_seconds = max(1, int(poll_seconds))
        self.job_timeout = int(job_timeout)
        self.failed_tag = failed_tag

    @classmethod
    def from_env(cls):
        def flag(name, default):
            return (os.environ.get(name, "").strip().lower() or default) in ("1", "true", "yes", "on")

        return cls(
            base_url=os.environ.get("TAGGER_BASE_URL", ""),
            api_key=os.environ.get("TAGGER_API_KEY", ""),
            taxonomy=os.environ.get("TAGGER_TAXONOMY", "full_taxonomy_v4"),
            glossary=os.environ.get("TAGGER_GLOSSARY", ""),
            brand_col=os.environ.get("TAGGER_BRAND_COL", BRAND_COL),
            include_brand=flag("TAGGER_INCLUDE_BRAND", "true"),
            batch_size=int(os.environ.get("TAGGER_BATCH_SIZE") or 50),
            timeout=int(os.environ.get("TAGGER_TIMEOUT") or 600),
            poll_seconds=int(os.environ.get("TAGGER_POLL_SECONDS") or 10),
            job_timeout=int(os.environ.get("TAGGER_JOB_TIMEOUT") or 3600),
            failed_tag=os.environ.get("TAGGER_FAILED_TAG", "productsystem_failed"),
        )

    @property
    def enabled(self):
        return bool(self.base_url and self.api_key and Workbook is not None)

    def why_disabled(self):
        if Workbook is None:
            return "openpyxl is not installed (pip install -r requirements.txt)"
        if not self.base_url:
            return "TAGGER_BASE_URL is not set"
        if not self.api_key:
            return "TAGGER_API_KEY is not set"
        return ""

    # -- transport ----------------------------------------------------------

    def _request(self, path, data=None, content_type="", timeout=None):
        request = urllib.request.Request(self.base_url + path, data=data,
                                         method="POST" if data is not None else "GET")
        request.add_header("X-API-Key", self.api_key)
        if content_type:
            request.add_header("Content-Type", content_type)
        try:
            with urllib.request.urlopen(request, timeout=timeout or self.timeout) as response:
                return response.read()
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")[:300]
            # A 401 here is the key, not the data: say so rather than letting it
            # look like a pipeline failure.
            raise EnrichError("%s: HTTP %s: %s" % (path, exc.code, detail)) from exc
        except (urllib.error.URLError, TimeoutError) as exc:
            raise EnrichError("%s: unreachable: %s" % (path, exc)) from exc

    # -- the job ------------------------------------------------------------

    def sheet_rows(self, batch):
        """The rows exactly as they are uploaded, for the sheet and for previewing."""
        return [
            {
                TITLE_COL: clean(product.get("title")),
                DESC_COL: clean(product.get("description")),
                # The real SKU: the pipeline prints it into the generated
                # description, so this column must hold what a shopper sees.
                SKU_COL: clean(product.get("sku")),
                self.brand_col: clean(product.get("brand")),
                REF_COL: str(product["ref"]),
            }
            for product in batch
        ]

    def _sheet(self, batch):
        header = [TITLE_COL, DESC_COL, SKU_COL, self.brand_col, REF_COL]
        return build_sheet(self.sheet_rows(batch), header)

    def _form_fields(self):
        # The same fields the web form posts, so a sync run and a run someone
        # kicks off from the UI produce the same output.
        return {
            "taxonomy": self.taxonomy,
            "title_col": TITLE_COL,
            "desc_col": DESC_COL,
            "sku_col": SKU_COL,
            "brand_col": self.brand_col,
            "include_brand": "1" if self.include_brand else "0",
            "glossary_category": self.glossary,
        }

    def run_job(self, batch):
        """Submit one batch, wait for it, return the result rows as dicts."""
        body, content_type = _multipart(self._form_fields(), "products.xlsx", self._sheet(batch))
        submitted = json.loads(self._request("/api/run", body, content_type) or b"{}")
        job_id = submitted.get("job_id")
        if not job_id:
            raise EnrichError("no job_id in response: " + json.dumps(submitted)[:200])

        deadline = time.monotonic() + self.job_timeout
        while True:
            if time.monotonic() > deadline:
                raise EnrichError("job %s still running after %ss" % (job_id, self.job_timeout))
            status = json.loads(self._request("/api/job-status/%s" % job_id, timeout=60) or b"{}")
            state = status.get("status")
            if state == "done":
                break
            if state != "running":
                raise EnrichError("job %s: %s: %s" % (job_id, state, str(status.get("error"))[:200]))
            time.sleep(self.poll_seconds)

        # The download is one-shot -- it pops the job and deletes the file -- so
        # take the bytes first and only then risk parsing them.
        content = self._request("/api/job-download/%s" % job_id, timeout=600)
        try:
            return read_sheet(content)
        except Exception as exc:  # the result is gone either way; say so plainly
            raise EnrichError("job %s downloaded but could not be read: %s" % (job_id, exc)) from exc

    # -- results ------------------------------------------------------------

    def collect(self, batch, rows):
        if not rows:
            raise EnrichError("result sheet is empty")
        if REF_COL not in rows[0]:
            raise EnrichError(
                "result has no %s column, cannot match products to rows; got %s"
                % (REF_COL, list(rows[0]))
            )
        sent = {str(product["ref"]): clean(product.get("brand")) for product in batch}
        out = {}
        for row in rows:
            ref = clean(row.get(REF_COL))
            if ref not in sent:
                print("  ! enrichment returned unknown %s %r, dropped" % (REF_COL, ref[:60]))
                continue
            body = str(row.get(DESC_COL) or "").strip()
            if not body or FAILED_TEXT in body:
                print("  ! %s: the pipeline could not translate it, dropped" % ref)
                continue
            tags = split_tags(row.get("tags"))
            # include_brand can append the brand to the tags, so a product the
            # tagger could not place may still come back with one tag.
            if not [t for t in tags if t.lower() != sent[ref].lower()]:
                # A taxonomy gap, not an outage: marked so it is findable in Admin.
                tags.append(self.failed_tag)
            out[ref] = Enrichment(
                ref=ref,
                # "title" (lower) is the merge output; "Title" is translation's.
                # They hold the same text -- prefer whichever is present.
                title=clean(row.get("title")) or clean(row.get(TITLE_COL)),
                body_html=body,
                seo_title=clean(row.get("SEO Title")),
                seo_description=clean(row.get("SEO Description")),
                handle=clean(row.get("Handle")),
                tags=tags,
                review_tags=clean(row.get(REVIEW_COL)),
            )
        return out

    def enrich(self, products, on_batch=None):
        """Run ``products`` through the pipeline; returns ref -> Enrichment.

        Each item needs ``ref`` and ``title``; ``description``, ``sku`` and
        ``brand`` are used when present. Products the pipeline drops are simply
        absent from the result, so the caller can tell "not enriched" from
        "enriched to nothing".
        """
        if not self.enabled:
            return {}
        wanted = [p for p in products if p.get("ref") and clean(p.get("title"))]
        if not wanted:
            return {}

        out = {}
        total = (len(wanted) + self.batch_size - 1) // self.batch_size
        for start in range(0, len(wanted), self.batch_size):
            batch = wanted[start : start + self.batch_size]
            number = start // self.batch_size + 1
            print("  enrichment batch %d/%d: %d product(s) through %r"
                  % (number, total, len(batch), self.taxonomy), flush=True)
            try:
                rows = self.run_job(batch)
                out.update(self.collect(batch, rows))
                if on_batch:
                    on_batch(out)
            except EnrichError as exc:
                # One bad batch should not cost the others their copy.
                print("  ! enrichment batch %d/%d failed: %s" % (number, total, str(exc)[:200]))
        return out
