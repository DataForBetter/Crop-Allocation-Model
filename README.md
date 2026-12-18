# When Gross Margin Picks the Wrong Crop

A crop allocation model built on thirty years of USDA cost and returns accounts,
and the finding that came out of building it.

**The finding.** Across 203 region-years where US corn and soybeans are both
reported, **21 per cent recommend a different crop depending on whether you
measure by gross margin or by full economic cost. Every one of those flips runs
the same way: corn on gross margin, soybeans on full cost. Not one runs the
other way.**

Gross margin is not occasionally wrong in either direction. It is
systematically biased toward corn, so a farm allocating acreage on gross margin
over-plants it. The bias is current, not historical: it appears nationally in
both 2024 and 2025, and in the Heartland, the largest corn region, in 2025.

Full write-up: **[docs/FINDINGS.md](docs/FINDINGS.md)**

---

## Why the two measures disagree

Gross margin counts the costs you pay out that season: seed, fertiliser, fuel,
hired labour. It ignores the machinery the crop wears out, the land it occupies
and the operator's own unpaid time, because no cheque is written for any of
them.

Those ignored costs are **55 per cent of total cost** on average, so this is not
a rounding error. And they do not fall evenly. Corn uses more machinery and more
of the operator's time per acre than soybeans, so charging for them takes away
more from corn.

Averaged nationally over 2021 to 2025, per planted acre:

| | Corn minus soybeans |
|---|---|
| Revenue | +$284 |
| Operating costs | +$204 |
| **Gross margin advantage** | **+$80** |
| Allocated overhead | +$40 |
| **Advantage after overhead** | **+$40** |

Corn earns $284 an acre more and costs $204 an acre more to grow. Half of what
is left then goes to the capital and land it uses. That is the whole mechanism.

**The decision rule it gives a farm manager:** corn has to beat soybeans on
gross margin by *more than the extra overhead it carries*, not merely beat it.
In the Heartland in 2025 that threshold is $40.99 an acre, corn led by $32.08,
and so corn was the wrong answer by $8.91.

---

## What is in here

```
scripts/prepare_data.py    USDA's long-format CSVs -> one tidy table, with integrity checks
scripts/analyse.py         produces every number quoted in FINDINGS.md
scripts/build_model.py     builds the Excel model
model/                     Crop_Allocation_Model.xlsx
docs/FINDINGS.md           the write-up, including what the analysis cannot tell you
data/                      the tidy table (442 region-years) and 9,492 cost line items
outputs/                   key_numbers.json and the paired region-year table
```

### The Excel model

`model/Crop_Allocation_Model.xlsx`, seven sheets, every figure a live formula
rather than a pasted value. Pick a region and a year from dropdowns and it pulls
that year's USDA accounts, then lets you override yields and prices with your
own.

| Sheet | What it does |
|---|---|
| Read me | Colour convention and which cells to edit |
| USDA data | The published accounts, untouched |
| Inputs | Region, year, yields, prices. Blue cells are yours to change |
| Model | Both bottom lines, side by side, built up line by line |
| Decision | Which crop each measure picks, whether they disagree, and by how much |
| Sensitivity | A price grid showing where the recommendation changes |
| Scenarios | Saved cases |

It uses INDEX/MATCH rather than XLOOKUP so it opens and recalculates in
LibreOffice and Google Sheets as well as Excel. Blue text is an input, black is
a formula, green is a link to another sheet.

---

## Data

USDA Economic Research Service, [Commodity Costs and
Returns](https://www.ers.usda.gov/data-products/commodity-costs-and-returns),
Recent Costs and Returns series. Corn 1996 to 2025, soybeans 1997 to 2025, seven
production regions plus a national total, all per planted acre.

USDA data is a US federal government work and in the public domain, so the two
source CSVs are included in `raw/` and the whole pipeline runs as cloned.

```bash
python scripts/prepare_data.py raw data
python scripts/analyse.py data/crop_economics.csv outputs
python scripts/build_model.py data/crop_economics.csv model/Crop_Allocation_Model.xlsx
```

`prepare_data.py` checks its own output against USDA's published totals and
names any row that disagrees by more than a dollar rather than silently
correcting it. One row of 442 fails that check (corn, Northern Crescent, 1996,
where the components sum $9.10 above the printed total). It is reported and left
as published. Details in FINDINGS.

---

## Scope

These are regional averages, so the model is a planning tool and not a
substitute for a farm's own accounts. It does not model crop rotation, which is a
real agronomic constraint on how far you can follow its answer. The opportunity
cost of land is only meaningful where farmland can be rented, which is true in
the US and not everywhere. And the hidden cost it exposes is hidden mainly from
owner-operators, since a farmer paying cash rent already carries land cost in
their operating budget.

Those limits, and the USDA survey rebasing that affects long comparisons, are
set out in [docs/FINDINGS.md](docs/FINDINGS.md).

---

Built by [Adeyemi Zainab](https://github.com/DataForBetter). Python, pandas,
openpyxl.
