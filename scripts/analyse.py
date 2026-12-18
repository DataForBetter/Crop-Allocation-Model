"""
Every number quoted in docs/FINDINGS.md is produced here.

    python analyse.py ../data/crop_economics.csv ../outputs

Writes outputs/key_numbers.json so the write-up can be checked against the data
rather than trusted.
"""

import json
import sys
from pathlib import Path
import pandas as pd

AO, AT = "above_operating", "above_total"


def load(path):
    d = pd.read_csv(path)
    return d


def gap_frequency(d):
    """How often does a crop cover its operating costs and not its total costs?"""
    sub = d.dropna(subset=[AO, AT])
    sub = sub.assign(gap=(sub[AO] > 0) & (sub[AT] < 0))
    return {
        "region_years": int(len(sub)),
        "in_gap": int(sub.gap.sum()),
        "share_pct": round(100 * sub.gap.mean(), 1),
        "by_crop": {k: round(100 * v, 1) for k, v in sub.groupby("crop").gap.mean().items()},
        "by_region": {k: round(100 * v, 1)
                      for k, v in sub.groupby("region").gap.mean().sort_values(ascending=False).items()},
    }


def paired(d):
    """One row per region-year with both crops present."""
    c = d[d.crop == "Corn"][["region", "year", AO, AT, "allocated_overhead", "operating_costs",
                             "gross_value", "yield_bu", "price_bu"]]
    s = d[d.crop == "Soybean"][["region", "year", AO, AT, "allocated_overhead", "operating_costs",
                                "gross_value", "yield_bu", "price_bu"]]
    m = c.merge(s, on=["region", "year"], suffixes=("_corn", "_soy")).dropna(
        subset=[f"{AO}_corn", f"{AT}_corn", f"{AO}_soy", f"{AT}_soy"])
    m["win_operating"] = (m[f"{AO}_corn"] > m[f"{AO}_soy"]).map({True: "Corn", False: "Soybean"})
    m["win_total"] = (m[f"{AT}_corn"] > m[f"{AT}_soy"]).map({True: "Corn", False: "Soybean"})
    m["flips"] = m.win_operating != m.win_total
    m["corn_lead"] = m[f"{AO}_corn"] - m[f"{AO}_soy"]
    m["corn_extra_overhead"] = m.allocated_overhead_corn - m.allocated_overhead_soy
    return m


def flip_rate(m):
    return {
        "region_years": int(len(m)),
        "flips": int(m.flips.sum()),
        "share_pct": round(100 * m.flips.mean(), 1),
        "by_region": {k: round(100 * v, 1)
                      for k, v in m.groupby("region").flips.mean().sort_values(ascending=False).items()},
        # which way the flips go, as "gross margin -> full cost"
        "direction": {f"{a} -> {b}": int(v) for (a, b), v in
                      m[m.flips].groupby(["win_operating", "win_total"]).size().items()},
    }


def mechanism(d, years=(2021, 2025)):
    """Why corn's advantage shrinks once overhead is charged. US total, recent years."""
    sub = d[(d.region == "U.S. total") & (d.year.between(*years))]
    g = sub.groupby("crop")[["gross_value", "operating_costs", "allocated_overhead",
                             "capital_recovery", "opp_cost_land", "opp_cost_labor"]].mean()
    corn, soy = g.loc["Corn"], g.loc["Soybean"]
    rev_adv = corn.gross_value - soy.gross_value
    op_adv = corn.operating_costs - soy.operating_costs
    return {
        "years": f"{years[0]}-{years[1]}",
        "region": "U.S. total",
        "corn_revenue_advantage": round(rev_adv, 0),
        "corn_extra_operating_cost": round(op_adv, 0),
        "corn_gross_margin_advantage": round(rev_adv - op_adv, 0),
        "corn_extra_overhead": round(corn.allocated_overhead - soy.allocated_overhead, 0),
        "corn_advantage_after_overhead": round(rev_adv - op_adv -
                                               (corn.allocated_overhead - soy.allocated_overhead), 0),
        "overhead_components": {
            "capital_recovery": round(corn.capital_recovery - soy.capital_recovery, 0),
            "opportunity_cost_of_land": round(corn.opp_cost_land - soy.opp_cost_land, 0),
            "opportunity_cost_of_unpaid_labour": round(corn.opp_cost_labor - soy.opp_cost_labor, 0),
        },
    }


def worked_example(m, region="Heartland", year=2025):
    r = m[(m.region == region) & (m.year == year)]
    if r.empty:
        return None
    r = r.iloc[0]
    return {
        "region": region, "year": int(year),
        "corn_above_operating": round(r[f"{AO}_corn"], 2),
        "soy_above_operating": round(r[f"{AO}_soy"], 2),
        "corn_above_total": round(r[f"{AT}_corn"], 2),
        "soy_above_total": round(r[f"{AT}_soy"], 2),
        "winner_on_operating": r.win_operating,
        "winner_on_total": r.win_total,
        "flips": bool(r.flips),
        "corn_lead_on_gross_margin": round(r.corn_lead, 2),
        "corn_extra_overhead": round(r.corn_extra_overhead, 2),
        "threshold_corn_must_beat": round(r.corn_extra_overhead, 2),
    }


def overhead_share(d):
    s = d.dropna(subset=["overhead_share"])
    return {
        "mean_pct": round(s.overhead_share.mean(), 1),
        "by_crop": {k: round(v, 1) for k, v in s.groupby("crop").overhead_share.mean().items()},
    }


def main(data_csv, out_dir):
    out = Path(out_dir); out.mkdir(parents=True, exist_ok=True)
    d = load(data_csv)
    m = paired(d)

    res = {
        "source": "USDA ERS Commodity Costs and Returns, Recent Costs and Returns",
        "coverage": {
            "corn_years": [int(d[d.crop == "Corn"].year.min()), int(d[d.crop == "Corn"].year.max())],
            "soybean_years": [int(d[d.crop == "Soybean"].year.min()), int(d[d.crop == "Soybean"].year.max())],
            "regions": sorted(d.region.unique()),
            "rows": int(len(d)),
        },
        "finding_1_gap_is_normal": gap_frequency(d),
        "finding_2_decision_flips": flip_rate(m),
        "finding_3_mechanism": mechanism(d),
        "worked_example": worked_example(m),
        "overhead_as_share_of_total_cost": overhead_share(d),
    }

    (out / "key_numbers.json").write_text(json.dumps(res, indent=2))
    m.to_csv(out / "paired_region_years.csv", index=False)

    g, f, mech, ex = (res["finding_1_gap_is_normal"], res["finding_2_decision_flips"],
                      res["finding_3_mechanism"], res["worked_example"])
    print(f"Coverage        {res['coverage']['rows']} region-years, "
          f"{len(res['coverage']['regions'])} regions")
    print(f"Finding 1       {g['in_gap']}/{g['region_years']} ({g['share_pct']}%) cover operating "
          f"costs but not total costs")
    print(f"                corn {g['by_crop']['Corn']}%  soybean {g['by_crop']['Soybean']}%")
    print(f"Finding 2       {f['flips']}/{f['region_years']} ({f['share_pct']}%) of paired "
          f"region-years flip the recommended crop")
    print(f"Finding 3       corn revenue advantage ${mech['corn_revenue_advantage']:.0f}, "
          f"extra operating cost ${mech['corn_extra_operating_cost']:.0f}")
    print(f"                gross margin advantage ${mech['corn_gross_margin_advantage']:.0f}, "
          f"extra overhead ${mech['corn_extra_overhead']:.0f}, "
          f"left over ${mech['corn_advantage_after_overhead']:.0f}")
    if ex:
        print(f"Worked example  {ex['region']} {ex['year']}: gross margin says {ex['winner_on_operating']}, "
              f"full cost says {ex['winner_on_total']}")
        print(f"                corn must lead by more than ${ex['threshold_corn_must_beat']:.2f} an acre")
    print(f"\nwrote {out/'key_numbers.json'} and {out/'paired_region_years.csv'}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
