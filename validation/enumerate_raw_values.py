# -*- coding: utf-8 -*-
import os, csv
from pathlib import Path
MANU = Path(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
DIRS = ["v2_tables", "jinhua_tables", os.path.join("data", "upstream_small"),
        os.path.join("data", "geo_tables")]
COLS = ["cohort_definition", "group", "scope", "cohort", "unit", "exposure_class",
        "metric", "definition", "route", "org_norm", "ab_name", "outcome", "source"]
seen = {c: set() for c in COLS}
for d in DIRS:
    for f in (MANU / d).glob("*.csv"):
        with open(f, encoding="utf-8-sig") as fh:
            for r in csv.DictReader(fh):
                for c in COLS:
                    if c in r and r[c]:
                        seen[c].add(r[c])
for c in COLS:
    print("\n==", c)
    for v in sorted(seen[c]):
        print("  ", v)
