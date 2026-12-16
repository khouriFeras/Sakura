# Sakura → unified-product-system → Shopify

```
sakura4group.com  →  sync.py plan  →  sync.py enrich           →  sync.py push
/api/products        what is new?     productsystem.jafarshop.com   Shopify drafts
```

`sakuraAPI.py` still works on its own for a plain JSON/Excel export.

## Setup

```bash
pip install -r requirements.txt
```

Fill in the three blank values in `.env`:

| Setting | What it is |
| --- | --- |
| `SHOPIFY_SHOP_DOMAIN` | the store to create products in, `<name>.myshopify.com` |
| `SHOPIFY_ACCESS_TOKEN` | Admin API token for that same store (`read_products`, `write_products`) |
| `TAGGER_API_KEY` | an API key of the unified product system |

## Run

```bash
python sync.py plan                       # read-only; writes sakura_plan.xlsx
python sync.py enrich --limit 2           # try two products first
python sync.py enrich                     # the rest; writes sakura_enriched.xlsx for review
python sync.py push --limit 1             # create one draft and look at it in Admin
python sync.py push
python sync.py prices                     # existing products: set Sakura's price
```

All of them take `--category fridges`, `--skus A,B` and `--limit N`.
Enriched products are saved and not sent again; `enrich --redo` forces it.

## Every night, in Docker

```bash
docker compose up -d --build    # on the server, next to a filled-in .env
docker compose logs -f
```

The container stays up and runs `sync.py push` at **00:00 and 12:00 Amman time**, and
`sync.py prices` 15 minutes after each (`crontab`), so
whatever Sakura added that day is waiting as drafts in the morning. After editing `crontab`
or the code, run `up -d --build` again; after editing `.env`, `docker compose up -d`.

- **Nobody has read these drafts.** The AI does get things wrong: read before publishing.
- **Archive a draft you do not want, do not delete it.** A deleted one is new again the next
  night. Archived products still count as existing.
- **Run it on one machine only.** Two copies at midnight can create a product twice.
- A night that fails or is missed needs nothing: the next run compares the whole catalog again.

## Upload rules

Products are created the way the Ekha uploader (`ikeah API`) creates them:

- **Draft**, vendor `SAKURA`, matched on SKU so nothing is created twice.
- **Title, description, SEO fields and URL handle** from the unified product system. If the
  handle is taken, `sakura-<sku>` is used.
- **Tags**: `sakura_API` on everything this sync creates, Sakura's category, the taxonomy tags
  and the brand.
- **Metafields** `custom.availability`, `custom.categories`, `custom.supplier_images`.
- **Price** with 3 decimals, plus `PRICE_MARKUP_PERCENT`.
- **Not enriched** does not mean not uploaded: `push` enriches what is missing, and a product
  the pipeline returns nothing for is created with Sakura's own copy, tagged
  `productsystem_error`. `productsystem_failed` means the tagger could not place it.
- **Existing products only ever get a new price**, from `prices`, live ones included. A price
  edited by hand in Shopify is put back to Sakura's. A change is held, and logged as `HELD`,
  when it is over 40%, the product is on sale (has a compare-at price) or it belongs to
  another vendor; `prices --skus <model>` applies it anyway.

Where Sakura differs from Ekha:

- **Markup is 0, not 16.** Ekha quotes before tax and the 16% adds it. Sakura's prices are
  its public, already round ones. Set `PRICE_MARKUP_PERCENT=16` to add it anyway.
- **Availability is not a tag**, only `custom.availability`: only the price of existing
  products is updated, so the tag would go stale.
- **Stock is not set.** Sakura publishes no quantities, so new products start at 0.
- **Look-alikes are held.** A model one character away from an unmatched store SKU, or one
  Sakura displays under a different code, is created only when named in `--skus`.
- **`sku_aliases.json`** maps Sakura's model to the store's SKU where they are named
  differently (the ZERO air conditioners). Without it they would be created twice.

## Tests

```bash
python -m unittest discover tests
```
