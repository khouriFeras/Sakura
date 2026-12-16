"""python -m unittest discover tests"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import enrich
import sync


def item(model, price="100", **kw):
    return {"model": model, "name": model, "brand": "TCL", "category": "كولرات",
            "price": price, "images": [], "specs": [], **kw}


def variant(sku, price="100.000", vendor="SAKURA"):
    return {"sku": sku, "price": price,
            "product": {"id": "gid://1", "title": "t", "status": "DRAFT", "vendor": vendor}}


def groups(plan):
    return {e.sku: e.group for e in plan}


class Plan(unittest.TestCase):
    def test_existing_matches_despite_case_and_punctuation(self):
        plan = sync.make_plan([item("BLUEVISION-VACUUM")], [variant("BLUEVISION vacuum")], [], {})
        self.assertEqual(plan[0].group, sync.EXISTS)
        self.assertEqual(plan[0].note, "")

    def test_price_difference_is_reported(self):
        plan = sync.make_plan([item("A-1", "200")], [variant("A-1", "180.000")], [], {})
        self.assertEqual(plan[0].note, "price: Sakura 200, store 180")

    def test_sku_under_another_vendor_counts_as_existing(self):
        plan = sync.make_plan([item("A-1")], [], [variant("A-1", vendor="Other")], {})
        self.assertEqual(plan[0].group, sync.EXISTS)

    def test_alias(self):
        plan = sync.make_plan([item("ZMSA-12HVT-EU")], [variant("Z-Cool-1")], [],
                              {"ZMSA-12HVT-EU": "Z-Cool-1"})
        self.assertEqual(plan[0].group, sync.EXISTS)

    def test_alias_missing_from_the_store_does_not_match(self):
        plan = sync.make_plan([item("ZMSA-12HVT-EU")], [], [], {"ZMSA-12HVT-EU": "Z-Cool-1"})
        self.assertEqual(plan[0].group, sync.NEW)

    def test_unavailable_or_unpriced_is_skipped(self):
        plan = sync.make_plan([item("A-1", available=False), item("B-2", "")], [], [], {})
        self.assertEqual(groups(plan), {"A-1": sync.SKIP, "B-2": sync.SKIP})

    def test_one_character_off_an_unmatched_store_sku_is_held(self):
        items, store = [item("TY-TWYR109")], [variant("TY-LWYR109")]
        self.assertEqual(sync.make_plan(items, store, [], {})[0].group, sync.HOLD)
        self.assertEqual(sync.make_plan(items, store, [], {}, ["TY-TWYR109"])[0].group, sync.NEW)

    def test_one_character_off_a_matched_store_sku_is_new(self):
        plan = sync.make_plan([item("TY-LWYR118"), item("TY-LWYR118S")], [variant("TY-LWYR118")], [], {})
        self.assertEqual(groups(plan), {"TY-LWYR118": sync.EXISTS, "TY-LWYR118S": sync.NEW})

    def test_contradicting_display_model_is_held(self):
        plan = sync.make_plan([item("GB3003SS", displayModel="GB3004SS"),
                               item("GB9016SS-silver", displayModel="GB9016SS")], [], [], {})
        self.assertEqual(groups(plan), {"GB3003SS": sync.HOLD, "GB9016SS-silver": sync.NEW})


class Copy(unittest.TestCase):
    def test_title(self):
        hob = item("GB9016SS", brand="BlueVISION", hobType="gas", gasBurners=5, electricPlates=0,
                   subtitle="Enameled panel")
        self.assertEqual(sync.english_title(hob),
                         "BlueVISION Built-in Gas Hob 5 Burners Enameled panel GB9016SS")
        ac = item("FAC18", brand="PHILIPS", category="مكيفات", capacityLabel="1.5 طن")
        self.assertEqual(sync.english_title(ac), "PHILIPS Wall-Mounted Split Air Conditioner 1.5 Ton FAC18")
        self.assertEqual(sync.english_title(item("TY-TWYR83")), "TCL Tabletop Water Cooler TY-TWYR83")

    def test_description_drops_lines_about_sibling_models(self):
        ac = item("Z-12-EUA", specs=["quiet", "12,000 BTU Z-12-EUA", "18,000 BTU Z-18-EUA"])
        self.assertEqual(sync.description(ac, {"Z-12-EUA", "Z-18-EUA", "Z-12-EU"}),
                         "Brand: TCL; Model: Z-12-EUA; 12,000 BTU Z-12-EUA; quiet")

    def test_created_by_the_ekha_rules(self):
        e = enrich.Enrichment("GB 1", title="عنوان", body_html="<p>x</p>", seo_title="s",
                              handle="عنوان-عربي", tags=["a"])
        p = sync.product_input(item("GB 1", "150", available=True,
                                    images=["https://x/1.jpg", "https://x/1.jpg", "https://youtu.be/v"]),
                               e, "SAKURA", 0)
        self.assertEqual((p["status"], p["handle"], p["title"], p["seo"]),
                         ("DRAFT", "عنوان-عربي", "عنوان", {"title": "s"}))
        self.assertEqual(p["tags"], ["sakura_API", "Water Cooler", "a", "TCL"])
        self.assertEqual([f["originalSource"] for f in p["files"]], ["https://x/1.jpg"])
        self.assertEqual({m["key"] for m in p["metafields"]},
                         {"availability", "categories", "supplier_images"})
        self.assertEqual((p["variants"][0]["price"], p["variants"][0]["taxable"]), ("150.000", True))
        self.assertNotIn("inventoryQuantities", p["variants"][0])

    def test_markup(self):
        self.assertEqual(sync.shopify_price(item("A", "100"), 16), "116.000")

    def test_without_a_result_sakuras_copy_is_used_and_marked(self):
        it = item("GB9010SS Enameled panel", specs=["a < b"])
        p = sync.product_input(it, sync.supplier_copy(it, "productsystem_error"), "SAKURA", 0)
        self.assertEqual(p["handle"], "sakura-gb9010ss-enameled-panel")
        self.assertEqual(p["descriptionHtml"], "<ul><li>a &lt; b</li></ul>")
        self.assertIn("productsystem_error", p["tags"])
        self.assertNotIn("seo", p)


class Prices(unittest.TestCase):
    def change(self, price, stored="100.000", markup=0, vendor="SAKURA", **kw):
        match = {**variant("A-1", stored, vendor), **kw}
        return sync.price_change(sync.make_plan([item("A-1", price)], [match], [], {})[0],
                                 "SAKURA", markup)

    def test_difference_is_applied(self):
        self.assertEqual(self.change("110"), ("110.000", ""))

    def test_nothing_to_change(self):
        self.assertIsNone(self.change("100"))
        self.assertIsNone(self.change(""))
        self.assertIsNone(self.change("100", "116.000", markup=16))

    def test_doubtful_changes_are_held(self):
        self.assertIn("40%", self.change("10")[1])
        self.assertIn("sale", self.change("110", compareAtPrice="120.000")[1])
        self.assertIn("Other", self.change("110", vendor="Other")[1])


class Collect(unittest.TestCase):
    def collect(self, **row):
        row = {"_ref": "A-1", "Title": "t", "Body (HTML)": "<p>b</p>", "tags": "", **row}
        return enrich.EnrichClient().collect([{"ref": "A-1", "brand": "TCL"}], [row])

    def test_failed_translation_is_dropped(self):
        self.assertEqual(self.collect(**{"Body (HTML)": "تعذر المعالجة: timeout"}), {})

    def test_brand_tag_alone_means_unplaced(self):
        self.assertEqual(self.collect(tags="TCL")["A-1"].tags, ["TCL", "productsystem_failed"])
        self.assertEqual(self.collect(tags="fridges,TCL")["A-1"].tags, ["fridges", "TCL"])


if __name__ == "__main__":
    unittest.main()
