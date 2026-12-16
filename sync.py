#!/usr/bin/env python3
"""
Sakura catalog -> unified-product-system -> Shopify.

    python sync.py plan       compare Sakura's catalog with the store (read-only)
    python sync.py enrich     run the new products through unified-product-system,
                              to read the copy before anything is uploaded
    python sync.py push       create the new products in Shopify, as drafts
    python sync.py prices     set the price of existing products to Sakura's

Products are created by the rules of the Ekha uploader (ikeah API): draft, the
pipeline's copy, SEO fields and URL handle, the supplier's category next to the
taxonomy tags, custom.* metafields, 3-decimal price. push enriches whatever has
not been enriched yet; a product the pipeline gives nothing for is still
created, with Sakura's own copy and the tag TAGGER_ERROR_TAG.

Every command re-reads the store first and matches on SKU (Sakura's model), so
only products the store does not have are ever enriched or created. Of a product
that already exists only the price is ever modified, and only by prices.

Each product lands in one group:
    NEW      not in the store
    EXISTS   in the store already, by SKU or through sku_aliases.json
    HOLD     might be in the store under another code; a person has to decide.
             Naming it in --skus releases it.
    SKIP     Sakura has no price for it, or lists it as unavailable

Settings come from .env (see .env.example).
"""

import argparse
import html
import json
import os
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlsplit

import requests
from openpyxl import Workbook
from openpyxl.styles import Font

from enrich import EnrichClient, Enrichment
from sakuraAPI import CATEGORY_SLUGS, RateLimiter, cell, fetch

HERE = Path(__file__).resolve().parent
ALIASES_FILE = HERE / "sku_aliases.json"
# Where results are written: next to this file, or the volume in Docker.
DATA = Path(os.environ.get("DATA_DIR") or HERE)
PLAN_XLSX = DATA / "sakura_plan.xlsx"
ENRICHED_JSON = DATA / "sakura_enriched.json"
ENRICHED_XLSX = DATA / "sakura_enriched.xlsx"

NEW, EXISTS, HOLD, SKIP = "NEW", "EXISTS", "HOLD", "SKIP"

# On everything this sync creates, like "bashiti_API" on the Bashiti products:
# the vendor alone does not tell them from the Sakura products added by hand.
SYNC_TAG = "sakura_API"

# Category as the API returns it -> English product type. Used for the title
# sent to the pipeline and as Shopify's product type.
PRODUCT_TYPES = {
    "ثلاجات": "Refrigerator",
    "كولرات": "Water Cooler",
    "مايكروويفات": "Microwave Oven",
    "جلايات": "Dishwasher",
    "مكيفات": "Air Conditioner",
    "غازات بلت إن": "Built-in Hob",
    "مراوح": "Fan",
    "مكانس روبوت": "Robot Vacuum Cleaner",
}
HOB_TYPES = {
    "gas": "Built-in Gas Hob",
    "electric": "Built-in Electric Hob",
    "mixed": "Built-in Gas and Electric Hob",
}
# More specific than the product type, for the title only: the tagger has to pick
# between wall and floor-standing units, and every AC Sakura sells is a wall one.
TITLE_NAMES = {"مكيفات": "Wall-Mounted Split Air Conditioner"}
IMAGE_EXTENSIONS = (".webp", ".jpg", ".jpeg", ".png", ".gif", ".avif", ".heic")


def load_env(path=HERE / ".env"):
    """Read .env into os.environ without overwriting anything already set."""
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, _, value = line.partition("=")
            os.environ.setdefault(key.strip(), value.strip())


# -- Shopify ---------------------------------------------------------------

VARIANTS_QUERY = """
query($search: String!, $cursor: String) {
  productVariants(first: 100, after: $cursor, query: $search) {
    nodes { id sku price compareAtPrice product { id title status vendor } }
    pageInfo { hasNextPage endCursor }
  }
}"""

# No identifier argument: productSet then only ever creates. A handle that is
# already taken comes back as an error instead of overwriting that product.
CREATE_MUTATION = """
mutation($input: ProductSetInput!) {
  productSet(input: $input, synchronous: true) {
    product { id handle status }
    userErrors { field message }
  }
}"""


PRICE_MUTATION = """
mutation($product: ID!, $variants: [ProductVariantsBulkInput!]!) {
  productVariantsBulkUpdate(productId: $product, variants: $variants) {
    productVariants { id price }
    userErrors { field message }
  }
}"""

# A bigger jump than this is more likely a typo at Sakura than a new price.
MAX_PRICE_CHANGE_PERCENT = 40


class ShopifyError(RuntimeError):
    pass


class HandleTaken(ShopifyError):
    pass


class Shopify:
    def __init__(self, domain, token, api_version):
        self.domain = domain
        self.url = f"https://{domain}/admin/api/{api_version}/graphql.json"
        self.session = requests.Session()
        self.session.headers["X-Shopify-Access-Token"] = token

    @classmethod
    def from_env(cls):
        domain = os.environ.get("SHOPIFY_SHOP_DOMAIN", "")
        token = os.environ.get("SHOPIFY_ACCESS_TOKEN", "")
        if not domain or not token:
            sys.exit("Set SHOPIFY_SHOP_DOMAIN and SHOPIFY_ACCESS_TOKEN in .env first.")
        return cls(domain, token, os.environ.get("SHOPIFY_API_VERSION") or "2026-01")

    def call(self, query, variables, attempts=5):
        """Only a throttled request is retried: Shopify did not run it. After a
        timeout a create may well have gone through, so that one is reported."""
        for attempt in range(1, attempts + 1):
            try:
                r = self.session.post(self.url, timeout=120,
                                      json={"query": query, "variables": variables})
            except requests.RequestException as e:
                raise ShopifyError(f"no answer from Shopify: {type(e).__name__}") from e
            if r.status_code != 429:
                if not r.ok:
                    raise ShopifyError(f"HTTP {r.status_code}: {r.text[:300]}")
                body = r.json()
                errors = body.get("errors")
                if not errors:
                    return body["data"]
                if "THROTTLED" not in json.dumps(errors):
                    raise ShopifyError(json.dumps(errors, ensure_ascii=False)[:500])
            if attempt < attempts:
                time.sleep(2 * attempt)
        raise ShopifyError("still throttled, try again later")

    def variants(self, search):
        cursor, out = None, []
        while True:
            page = self.call(VARIANTS_QUERY, {"search": search, "cursor": cursor})["productVariants"]
            out.extend(page["nodes"])
            if not page["pageInfo"]["hasNextPage"]:
                return out
            cursor = page["pageInfo"]["endCursor"]

    def create(self, product):
        result = self.call(CREATE_MUTATION, {"input": product})["productSet"]
        errors = result["userErrors"]
        if errors:
            message = "; ".join(e["message"] for e in errors)
            taken = any("handle" in f"{e.get('field')} {e['message']}".lower()
                        and re.search(r"taken|already|unique", e["message"], re.I) for e in errors)
            raise (HandleTaken if taken else ShopifyError)(message)
        return result["product"]

    def set_price(self, variant, price):
        result = self.call(PRICE_MUTATION, {
            "product": variant["product"]["id"],
            "variants": [{"id": variant["id"], "price": price}]})["productVariantsBulkUpdate"]
        if result["userErrors"]:
            raise ShopifyError("; ".join(e["message"] for e in result["userErrors"]))


# -- planning --------------------------------------------------------------

@dataclass
class Entry:
    item: dict
    group: str
    note: str = ""
    match: dict | None = None      # the store variant, for EXISTS

    @property
    def sku(self):
        return self.item["model"].strip()


def key(sku):
    """SKUs compare on letters and digits only: the store has "BLUEVISION
    vacuum" where the feed says "BLUEVISION-VACUUM"."""
    return re.sub(r"[^a-z0-9]", "", str(sku or "").lower())


def one_edit_apart(a, b):
    """Same length with one character changed, or one character longer."""
    if len(a) == len(b):
        return sum(x != y for x, y in zip(a, b)) == 1
    if len(a) > len(b):
        a, b = b, a
    return len(b) - len(a) == 1 and any(b[:i] + b[i + 1:] == a for i in range(len(b)))


def feed_price(item):
    """Sakura's price as a float, or None. It arrives as text, "" when unset."""
    try:
        price = float(item.get("price"))
    except (TypeError, ValueError):
        return None
    return price if price > 0 else None


def shopify_price(item, markup_percent):
    return f"{feed_price(item) * (1 + markup_percent / 100):.3f}"


def price_change(entry, vendor, markup_percent):
    """(new price, reason to hold it) for an existing product, or None when there
    is nothing to change."""
    if entry.group != EXISTS or feed_price(entry.item) is None:
        return None
    new, old = shopify_price(entry.item, markup_percent), float(entry.match["price"])
    if abs(float(new) - old) < 0.001:
        return None
    hold = ""
    if entry.match["product"]["vendor"].lower() != vendor.lower():
        hold = f"sold under vendor {entry.match['product']['vendor']!r}"
    elif entry.match.get("compareAtPrice"):
        hold = "on sale in the store"
    elif old and abs(float(new) - old) / old * 100 > MAX_PRICE_CHANGE_PERCENT:
        hold = f"changes by more than {MAX_PRICE_CHANGE_PERCENT}%"
    return new, hold


def make_plan(items, vendor_variants, other_variants, aliases, released=()):
    """Sort the feed into groups. ``vendor_variants`` is everything the store
    holds for this vendor, ``other_variants`` the same SKUs found elsewhere."""
    store = {}
    for v in list(other_variants) + list(vendor_variants):     # ours win
        if key(v["sku"]):
            store[key(v["sku"])] = v
    released = {key(s) for s in released}

    def lookup(item):
        return store.get(key(item["model"])) or store.get(key(aliases.get(item["model"].strip())))

    matches = [lookup(item) for item in items]
    claimed = {key(v["sku"]) for v in matches if v}
    unclaimed = [v for v in vendor_variants if key(v["sku"]) and key(v["sku"]) not in claimed]

    plan = []
    for item, match in zip(items, matches):
        model = key(item["model"])
        shown = key(item.get("displayModel"))
        near = next((v for v in unclaimed if one_edit_apart(model, key(v["sku"]))), None)
        if match:
            note = ""
            price = feed_price(item)
            if price and abs(price - float(match["price"])) >= 0.001:
                note = f"price: Sakura {price:g}, store {float(match['price']):g}"
            plan.append(Entry(item, EXISTS, note, match))
        elif item.get("available") is False:
            plan.append(Entry(item, SKIP, "unavailable at Sakura"))
        elif feed_price(item) is None:
            plan.append(Entry(item, SKIP, "Sakura has no price for it"))
        elif near and model not in released:
            plan.append(Entry(item, HOLD, f"store has {near['sku']!r}, one character different"))
        elif shown and not model.startswith(shown) and model not in released:
            plan.append(Entry(item, HOLD, f"Sakura displays this model as {item['displayModel']!r}"))
        else:
            plan.append(Entry(item, NEW))
    return plan


def read_store(shopify, items, vendor):
    """(this vendor's variants, variants of other vendors with a SKU we carry)."""
    ours = shopify.variants(f'vendor:"{vendor}"')
    models = [item["model"].strip() for item in items]
    wanted = {key(m) for m in models}
    found = []
    for i in range(0, len(models), 20):
        search = " OR ".join(f'sku:"{m}"' for m in models[i:i + 20])
        found += [v for v in shopify.variants(search) if key(v["sku"]) in wanted]
    return ours, found


# -- what goes into the pipeline, and what comes out -------------------------

def english_title(item):
    """The feed's name is only the model code, which the pipeline cannot turn
    into a title a shopper would understand."""
    model = item["model"].strip()
    category = str(item.get("category") or "").strip()
    parts = [item.get("brand"),
             HOB_TYPES.get(item.get("hobType")) or TITLE_NAMES.get(category)
             or PRODUCT_TYPES.get(category, category)]
    # TCL codes its coolers TY-L... (floor-standing) and TY-T... (tabletop); the
    # specs mostly leave it out and the tagger has a category for each.
    stands = re.match(r"T[XY]-([LT])", model) if category == "كولرات" else None
    if stands:
        parts.insert(1, {"L": "Floor-Standing", "T": "Tabletop"}[stands[1]])
    burners = (item.get("gasBurners") or 0) + (item.get("electricPlates") or 0)
    if burners:
        parts.append(f"{burners} Burners")
    if item.get("capacityLabel"):
        parts.append(item["capacityLabel"].replace("طن", "Ton"))
    if item.get("subtitle") and key(item["subtitle"]) not in key(model):
        parts.append(item["subtitle"])
    return " ".join(str(p).strip() for p in parts + [model] if p)


def description(item, all_models):
    """Brand first: the pipeline strips a brand it does not find in here. It
    also only reads the first 900 characters, so lines about this very model
    come next, and lines about a sibling model (the ACs list every capacity on
    every product) are left out."""
    model = item["model"].strip()
    own, rest = [], []
    for spec in item.get("specs") or []:
        named = set(re.findall(r"[A-Za-z0-9-]+", str(spec))) & all_models
        if model in named:
            own.append(str(spec))
        elif not named:
            rest.append(str(spec))
    lines = [f"Brand: {item.get('brand')}", f"Model: {model}"]
    if item.get("capacityLabel"):      # else "1 Ton" in the title is taken for a weight
        lines.append(f"قدرة التبريد: {item['capacityLabel']} تبريد")
    if item.get("subtitle") == "Enameled panel":    # all that tells it from the steel one
        lines.append("السطح: مطلي بالمينا (Enameled)، وليس ستانلس ستيل")
    lines += own + rest
    # Trade name for tempered glass; left as is, the model makes up a meaning.
    return "; ".join(line.strip().rstrip(".") for line in lines).replace("سكريت", "زجاج مقسّى (سكريت)")


def sku_handle(sku):
    """The handle of the Sakura products already in the store. Unique, so it is
    what a product falls back to when its generated handle is taken."""
    return "sakura-" + re.sub(r"[^a-z0-9]+", "-", sku.lower()).strip("-")


def is_image(url):
    """One URL that is not an image makes Shopify reject the whole product."""
    return str(url).startswith("http") and urlsplit(url).path.lower().endswith(IMAGE_EXTENSIONS)


def supplier_copy(item, error_tag):
    """Stands in for the pipeline's result when there is none."""
    specs = "".join(f"<li>{html.escape(str(s))}</li>" for s in item.get("specs") or [])
    return Enrichment(item["model"].strip(), title=english_title(item),
                      body_html=f"<ul>{specs}</ul>" if specs else "", tags=[error_tag])


def product_input(item, enriched, vendor, markup_percent):
    sku = item["model"].strip()
    category = str(item.get("category") or "").strip()
    product_type = PRODUCT_TYPES.get(category, category)
    availability = "AVAILABLE" if item.get("available") else ""    # most items do not say
    images = [u for u in dict.fromkeys([item.get("coverImage"), *(item.get("images") or [])])
              if is_image(u)]
    metafields = {
        "availability": availability,
        "categories": category,
        "supplier_images": json.dumps(images, separators=(",", ":")) if images else "",
    }
    # Availability is not a tag, unlike on Ekha's products: nothing here updates
    # an existing product, so it would go stale.
    tags = [SYNC_TAG, product_type, *enriched.tags, item.get("brand")]
    seo = {"title": enriched.seo_title, "description": enriched.seo_description}
    product = {
        "handle": enriched.handle or sku_handle(sku),
        "title": enriched.title,
        "descriptionHtml": enriched.body_html,
        "vendor": vendor,
        "productType": product_type,
        "tags": list(dict.fromkeys(t for t in tags if t))[:250],
        "status": "DRAFT",
        "metafields": [{"namespace": "custom", "key": k, "type": "single_line_text_field", "value": v}
                       for k, v in metafields.items() if v],
        "files": [{"originalSource": u, "contentType": "IMAGE", "alt": enriched.title[:512]}
                  for u in images],
        "productOptions": [{"name": "Title", "values": [{"name": "Default Title"}]}],
        "variants": [{
            "optionValues": [{"optionName": "Title", "name": "Default Title"}],
            "sku": sku,
            "price": shopify_price(item, markup_percent),
            "taxable": True,
            # Sakura publishes no quantities. As with an Ekha item whose quantity
            # is missing, stock is left unset rather than guessed.
            "inventoryPolicy": "DENY",
            "inventoryItem": {"tracked": True, "requiresShipping": True},
        }],
    }
    if any(seo.values()):
        product["seo"] = {k: v for k, v in seo.items() if v}
    return product


ENRICHED_FIELDS = ["ref", "title", "body_html", "seo_title", "seo_description",
                   "handle", "tags", "review_tags"]


def load_enriched():
    if not ENRICHED_JSON.exists():
        return {}
    rows = json.loads(ENRICHED_JSON.read_text(encoding="utf-8"))
    return {row["ref"]: Enrichment(**row) for row in rows}


def save_enriched(enriched):
    rows = [{f: getattr(e, f) for f in ENRICHED_FIELDS} for e in enriched.values()]
    ENRICHED_JSON.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    write_sheet(ENRICHED_XLSX,
                ["SKU", "Title", "Tags", "Tags to review", "SEO title", "SEO description", "Description"],
                [[e.ref, e.title, ", ".join(e.tags), e.review_tags, e.seo_title,
                  e.seo_description, e.body_html] for e in enriched.values()])


def write_sheet(path, header, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True)
        ws.column_dimensions[c.column_letter].width = 30
    ws.freeze_panes = "A2"
    for row in rows:
        ws.append([cell(v) for v in row])
    try:
        wb.save(path)
    except PermissionError:
        print(f"! {path.name} is open in Excel, so it was not updated", file=sys.stderr)


# -- commands --------------------------------------------------------------

def cmd_plan(plan, args, shopify):
    write_sheet(PLAN_XLSX,
                ["Group", "SKU", "Brand", "Category", "Sakura price", "Store price",
                 "Price if created",
                 "Store status", "Store title", "Note"],
                [[e.group, e.sku, e.item.get("brand"), e.item.get("category"), feed_price(e.item),
                  float(e.match["price"]) if e.match else None,
                  float(shopify_price(e.item, args.markup)) if e.group in (NEW, HOLD) else None,
                  e.match["product"]["status"] if e.match else None,
                  e.match["product"]["title"] if e.match else None, e.note] for e in plan])
    for e in plan:
        if e.group != EXISTS:
            price = shopify_price(e.item, args.markup) if e.group == NEW else ""
            print(f"  {e.group:<5} {e.sku:<26} {price or e.note}")
    print(f"  New products are priced at Sakura's price {args.markup:+g}%")
    print(f"  {sum(1 for e in plan if e.group == EXISTS and e.note)} existing product(s) "
          f"have a different price from Sakura's")
    print(f"Wrote {PLAN_XLSX.name}")


def enrich_new(entries, args):
    """Send ``entries`` through the pipeline and save what comes back."""
    client = EnrichClient.from_env()
    if not client.enabled:
        print(f"  ! unified-product-system is not configured: {client.why_disabled()}")
        return {}
    enriched = load_enriched()
    print(f"Sending {len(entries)} product(s) to {client.base_url} (taxonomy {client.taxonomy!r})")
    results = client.enrich(
        [{"ref": e.sku, "sku": e.sku, "brand": e.item.get("brand"),
          "title": english_title(e.item), "description": description(e.item, args.all_models)}
         for e in entries],
        # After every batch: each one costs money, a later failure must not lose it.
        on_batch=lambda done: save_enriched({**enriched, **done}))
    print(f"Enriched {len(results)} of {len(entries)}")
    return results


def cmd_enrich(plan, args, shopify):
    enriched = load_enriched()
    todo = [e for e in plan if e.group == NEW and (args.redo or e.sku not in enriched)]
    if args.limit:
        todo = todo[:args.limit]
    if not todo:
        print("Every new product is already enriched (--redo to run them again).")
        return
    results = enrich_new(todo, args)
    if results:
        print(f"Check the copy in {ENRICHED_XLSX.name}, then run: python sync.py push")
    missing = [e.sku for e in todo if e.sku not in results]
    if missing:
        sys.exit(f"No result for: {', '.join(missing)}")


def cmd_push(plan, args, shopify):
    new = [e for e in plan if e.group == NEW]
    if args.limit:
        new = new[:args.limit]
    if not new:
        print("Nothing new to create.")
        return
    waiting = [e for e in new if e.sku not in load_enriched()]
    if waiting:
        enrich_new(waiting, args)
    enriched = load_enriched()
    error_tag = os.environ.get("TAGGER_ERROR_TAG") or "productsystem_error"

    print(f"Creating {len(new)} draft(s) in {shopify.domain}, "
          f"priced at Sakura's price {args.markup:+g}%")
    failed = 0
    for e in new:
        copy = enriched.get(e.sku) or supplier_copy(e.item, error_tag)
        product = product_input(e.item, copy, args.vendor, args.markup)
        try:
            try:
                made = shopify.create(product)
            except HandleTaken:
                if product["handle"] == sku_handle(e.sku):
                    raise
                product["handle"] = sku_handle(e.sku)
                made = shopify.create(product)
        except ShopifyError as err:
            failed += 1
            print(f"  FAILED  {e.sku}: {err}")
        else:
            note = "" if e.sku in enriched else f"  (Sakura's own copy, tagged {error_tag})"
            print(f"  created {e.sku}  {made['id']}{note}")
    if failed:
        sys.exit(f"{failed} of {len(new)} failed. Run plan again before retrying.")


def cmd_prices(plan, args, shopify):
    changes = [(e, *c) for e in plan if (c := price_change(e, args.vendor, args.markup))]
    if args.limit:
        changes = changes[:args.limit]
    if not changes:
        print("Every price already matches Sakura's.")
        return
    released = {key(s) for s in args.skus.split(",") if s.strip()}
    updated = failed = held = 0
    for e, new, hold in changes:
        line = f"{e.match['sku']}: {e.match['price']} -> {new}  ({e.match['product']['status']})"
        if hold and key(e.sku) not in released:
            held += 1
            print(f"  HELD    {line}: {hold}; to apply it: --skus \"{e.sku}\"")
            continue
        try:
            shopify.set_price(e.match, new)
        except ShopifyError as err:
            failed += 1
            print(f"  FAILED  {line}: {err}")
        else:
            updated += 1
            print(f"  updated {line}")
    print(f"Prices: {updated} updated, {held} held, {failed} failed")
    if failed:
        sys.exit(1)


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    load_env()

    ap = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0],
                                 epilog="Run plan first. See README.md.")
    ap.add_argument("command", choices=["plan", "enrich", "push", "prices"])
    ap.add_argument("--category", "-c", help="one category: " + ", ".join(CATEGORY_SLUGS))
    ap.add_argument("--skus", default="", help="comma separated models; also releases held ones")
    ap.add_argument("--limit", type=int, default=0, help="at most this many products")
    ap.add_argument("--redo", action="store_true", help="enrich: run already enriched products again")
    args = ap.parse_args()
    args.vendor = os.environ.get("SHOPIFY_VENDOR") or "SAKURA"
    args.markup = float(os.environ.get("PRICE_MARKUP_PERCENT") or 0)
    named = [s.strip() for s in args.skus.split(",") if s.strip()]

    shopify = Shopify.from_env()
    items = [p for p in fetch(RateLimiter()) if str(p.get("model") or "").strip()]
    if not items:
        sys.exit("Sakura returned no products.")
    args.all_models = {p["model"].strip() for p in items}
    aliases = json.loads(ALIASES_FILE.read_text(encoding="utf-8")) if ALIASES_FILE.exists() else {}
    plan = make_plan(items, *read_store(shopify, items, args.vendor), aliases, named)

    # Narrowed only now: near-duplicates are judged against the whole catalog.
    if args.category:
        wanted = CATEGORY_SLUGS.get(args.category.lower(), args.category)
        plan = [e for e in plan if str(e.item.get("category") or "").strip() == wanted]
    if named:
        plan = [e for e in plan if key(e.sku) in {key(s) for s in named}]
    if not plan:
        sys.exit("Nothing in Sakura's catalog matches that.")

    counts = {g: sum(e.group == g for e in plan) for g in (NEW, EXISTS, HOLD, SKIP)}
    print(f"{shopify.domain}: " + ", ".join(f"{n} {g}" for g, n in counts.items()))
    {"plan": cmd_plan, "enrich": cmd_enrich, "push": cmd_push,
     "prices": cmd_prices}[args.command](plan, args, shopify)


if __name__ == "__main__":
    try:
        main()
    except ShopifyError as e:
        sys.exit(f"Shopify: {e}")
    except requests.RequestException as e:
        sys.exit(f"Could not read Sakura's catalog: {e}")
