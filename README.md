# Product Catalogue Updater

Updates the **Product Excel** (price, MRP, stock) from the **Farmer Extract Excel**, matching products
by meaning rather than exact text, and reports everything it could not match with confidence.

## Files

| File | Purpose |
|---|---|
| `update_products.py` | The tool (single file; only dependency is `openpyxl`) |
| `matching_rules.json` | Editable vocabulary: synonyms (e.g. *palak = spinach*, Hindi names), noise words, category hints |
| `manual_mappings.csv` | Decisions a human has made for flagged products; applied automatically on every later run |
| `test_update_products.py` | 24 automated tests |

## How to run

```bash
pip install openpyxl
python update_products.py Product_Details_XL.xls Farmer_Extract_XL.xls --out-dir output
```

Produces in `output/`:

* **`Product_Details_XL_Updated.xlsx`**: the catalogue, same sheet and columns; only `price`, `mrp_price`, `stock` of matched rows differ
* **`Update_Report.xlsx`**: *Summary*, *Updated* (old -> new, how matched), *Review Needed*, *Unmatched*, *Data Quality*

Useful options: `--dry-run` (report only, write nothing to the catalogue) · `--stock-basis delivered` · `--high/--low/--margin` (thresholds) · `--help`.

**Reviewing flagged items:** open *Review Needed*, pick the right `item_code`, add a line
`Rose Apple,22001` to `manual_mappings.csv`, re-run. That product is then automatic forever.

## Approach

1. **Read by content, not extension.** Both supplied `.xls` files are really `.xlsx` inside; true legacy `.xls` is auto-converted via LibreOffice; the extract may also be `.csv`. Column headers are found by alias, so renamed headers (e.g. *Delivered Quantity*) still work. Formula cells in the extract (e.g. *Count of Pack*) are read as values.
2. **Normalise names.** Lower-case, Unicode-normalise, drop noise words (*natural, fresh, approx...*) and embedded pack sizes (*"1 pc"*), apply synonyms (Hindi/local names -> English), singularise.
3. **Score name similarity** between each extract product and each distinct catalogue product: order-independent (word sets), typo-tolerant (character similarity per word), and weighted so rare words count more than common ones (*"Rose"* matters more than *"Apple"*). A category hint (*Fruits* vs *Ready to Eat*) adds a small bonus/penalty.
4. **Decide:** score >= 0.80 and a clear lead over the runner-up -> auto-match; 0.55-0.80 or a close runner-up -> **Review**; < 0.55 -> **Unmatched**. Near-twin listings (e.g. *Chilli Powder* vs *Red Chilli Powder*) therefore go to review instead of being guessed.
5. **Pick the variant.** The catalogue stores each pack size as its own row, so the extract's *Pack Size + Unit* selects the row (250 g vs 500 g; a `950 - 1050 gm` child name counts as ~1 kg). No variant with that pack size -> **Review**, never "closest size".
6. **Validate, then write** only `price`, `mrp_price`, `stock`. After saving, the tool re-reads the output and **aborts if any other cell differs from the source**.

## Value rules and data handling

* **Sale Price / MRP:** overwritten. Blank, zero or unreadable values never overwrite; the existing value is kept and a warning logged. If the result would have Sale Price > MRP the row is flagged, not applied.
* **Stock:** *existing + Count of Pack* (see decision below). Same product in several extract rows -> quantities add up; conflicting prices for it -> flagged.
* **Flagged, not applied:** negative quantity, fractional pack count, *Count of Pack* != *Delivered / Pack Size*, a row with no usable values.
* **Not used as a key:** `product_id`. It is **not unique** in the supplied catalogue (10 values shared by unrelated products), so rows are tracked by position. This and other catalogue oddities are listed in *Data Quality* and left unmodified.

## Results on the supplied files

| Extract product | Outcome |
|---|---|
| Palak | Updated, row 89 (22004): price 29, MRP 30 (unchanged), stock 990 -> 1035 |
| Yellow Capsicum | Updated, row 517 (22014, 250 g variant chosen by pack size): price 69 -> 55, MRP 70 -> 55, stock 0 -> 8 |
| Raw Banana | Updated, row 527 (22020): price 25 -> 21, MRP 25, stock 1 -> 5 |
| Papaya | Updated, row 522 (22016): price/MRP 55 (unchanged), stock 3 -> 8 |
| Rose Apple | **Review**: catalogue has only 500 g and 1 kg; the extract is a 250 g pack (price 45) |
| Cauliflower, Lettuce Green, Mint Leaves | **Unmatched**: not in the catalogue |
| Beetroot Ooty | **Unmatched**: only "Kanji Drink (Beetroot)" exists, a different product |

## Decision to confirm: what "Delivered Quantity" means for stock

Catalogue stock is counted in **sale packs** and prices are per pack. The extract's *Delivered Qnty* is in
bulk units (Yellow Capsicum: **2 kg**, sold as 250 g packs priced 55). Adding 2 would understate stock by 4x,
so by default the tool adds *Count of Pack* (= Delivered / Pack Size = **8**). For every other matched item the
two numbers are identical. To add the raw Delivered Qnty instead: `--stock-basis delivered`.

## Testing

`python -m unittest -v test_update_products.py` covers word order, typos, Hindi names, wrong-product rejection,
variant selection, missing / messy values, conflicts, duplicates, mappings, file-format sniffing and that no other cell is touched.
The matcher was also stress-tested on the real catalogue with about 1,200 shuffled or misspelled real product names: no wrong auto-matches (uncertain cases go to review).
