# Findings

Thirty years of US corn and soybean cost and returns accounts, from the USDA
Economic Research Service. 442 region-years across seven production regions and
a national total.

Every number below is produced by `scripts/analyse.py` and written to
`outputs/key_numbers.json`. Nothing here is estimated.

---

## The question

A farm with fixed acreage has to split it between corn and soybeans. The normal
way to decide is gross margin: revenue minus the costs you pay out that season.

USDA publishes a second bottom line alongside it. The same revenue, minus those
operating costs, and also minus the machinery the crop wears out, the land it
occupies and the operator's own unpaid time. USDA calls the result *residual
returns to management and risk*. Owned land is valued at the local cash rental
rate and unpaid labour at the off-farm wage the operator could have earned.

This project asks a narrow question. **How often do those two measures disagree
about which crop to plant, and is the disagreement in a predictable direction?**

---

## 1. More than half the cost is the part gross margin ignores

Allocated overhead averages **55 per cent of total cost**: 49 per cent for corn
and 60 per cent for soybeans.

That is the reason the rest of this matters. Gross margin is not leaving out a
rounding error. It is leaving out most of what it costs to grow the crop.

## 2. Covering operating costs and not total costs is the normal state

In **260 of 442 region-years, 59 per cent**, a crop earned more than its
operating costs and less than its total economic costs.

| | Share of region-years |
|---|---|
| Corn | 67% |
| Soybeans | 51% |

A farm reading its own gross margin in those years sees a crop that paid for
itself. Charge it for the land and machinery it used and it did not.

This is not a claim that those farms were failing. It is what the accounts say
when you charge a business for assets it already owns, and across US row
cropping it is the ordinary case rather than the exception.

## 3. The recommended crop flips 21 per cent of the time, always the same way

Of the 203 region-years where both crops are reported, **43, or 21 per cent,
recommend a different crop depending on which measure you use.**

Every single one of those 43 flips runs **corn on gross margin, soybeans on full
cost**. Not one runs the other way.

That is the result. Gross margin does not disagree with full cost at random. It
is **systematically biased toward corn**, so a farm allocating on gross margin
is not occasionally wrong in either direction. It over-plants corn.

Flip rate by region:

| Region | Flip rate |
|---|---|
| Southern Seaboard | 34% |
| U.S. total | 31% |
| Heartland | 21% |
| Northern Great Plains | 17% |
| Northern Crescent | 17% |
| Eastern Uplands | 14% |
| Prairie Gateway | 14% |

It is current, not historical. It happens at the national level in both 2024 and
2025, and in the Heartland, the largest corn region, in 2025.

## 4. Why: corn's advantage halves once you charge for capital and land

Averaged across 2021 to 2025 at the national level, per planted acre:

| | Corn minus soybeans |
|---|---|
| Revenue | **+$284** |
| Operating costs | +$204 |
| **Gross margin advantage** | **+$80** |
| Allocated overhead | +$40 |
| **Advantage after overhead** | **+$40** |

Corn earns 284 dollars an acre more than soybeans, which sounds decisive, and
costs 204 dollars an acre more to grow. The real advantage is 80 dollars, not
284.

Corn then carries about 40 dollars more overhead: machinery capital recovery
+$11, opportunity cost of land +$9, opportunity cost of unpaid labour +$11, and
smaller amounts of general overhead and taxes.

**So half of corn's remaining advantage goes to the capital and land it uses.**
That is the mechanism, and it is why the flips all point one way.

## 5. The rule this gives a farm manager

> Corn has to beat soybeans on gross margin by **more than the extra overhead it
> carries**, not merely beat it. Slightly ahead means behind.

In the Heartland in 2025 that threshold is **$40.99 an acre**:

| | Corn | Soybeans |
|---|---|---|
| Margin above operating costs | $364.53 | $332.45 |
| Margin above all costs | **−$124.19** | **−$115.28** |

Corn leads by $32.08 on gross margin and carries $40.99 more overhead, so it is
behind by $8.91. Corn's price would have to rise from $3.92 to $3.96 a bushel to
break even against soybeans.

Nine dollars an acre is a narrow margin, and that is the honest headline. The
recommendation is not robust. A five per cent move in either price reverses it.
The model's sensitivity grid shows exactly where the boundary sits.

---

## What this cannot tell you

**These are regional averages, not any farm's accounts.** The model is a
planning tool. A real allocation decision needs that farm's own yields, land
quality and cost structure. The direction of the bias should hold. Its size
will not.

**It ignores rotation, which is a real agronomic constraint.** Corn after corn
yields less and costs more in nitrogen than corn after soybeans. A farm cannot
plant 100 per cent of whichever crop wins, and the model does not stop you
modelling that. Treat the output as a lean, not an instruction.

**The opportunity cost of land is only meaningful where land can be rented.**
USDA values owned land at the local cash rental rate, which works because US
farmland has a deep rental market. The same method would not transfer to a
setting without one.

**The gap is less of a trap for tenants than for owners.** A farmer paying cash
rent already has land cost in their operating budget. The hidden cost here is
hidden mainly from owner-operators.

**USDA rebases these accounts periodically.** Corn carries six survey bases from
1996 to 2021 and soybeans six from 1997 to 2023. A series crossing a rebase is
not strictly comparable. The base is recorded for every row in the data.

**One source row does not add up.** Corn, Northern Crescent, 1996: operating and
overhead totals sum to $324.63 while USDA prints $315.53 for total costs listed.
USDA's own net value agrees with its printed total, so the printed total is used
and the discrepancy is left visible rather than corrected. It is one row in 442
and does not affect any finding above.

---

## Reproducing this

```bash
# 1. Download from https://www.ers.usda.gov/data-products/commodity-costs-and-returns
#    Recent Costs and Returns, CSV, for Corn and Soybeans. Save as raw/corn.csv
#    and raw/soybean.csv.
python scripts/prepare_data.py raw data        # builds the tidy table, runs integrity checks
python scripts/analyse.py data/crop_economics.csv outputs   # every number in this document
python scripts/build_model.py data/crop_economics.csv model/Crop_Allocation_Model.xlsx
```

`prepare_data.py` checks its own output against USDA's published totals and
reports any row that disagrees by more than a dollar rather than silently
correcting it.
