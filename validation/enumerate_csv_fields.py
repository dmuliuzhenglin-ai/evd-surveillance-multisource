# -*- coding: utf-8 -*-
"""Dump CSV headers and representative raw values for dictionary enumeration."""
import os, csv
from pathlib import Path

MANU = Path(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
DIRS = ["v2_tables", "jinhua_tables", os.path.join("data", "upstream_small"),
        os.path.join("data", "geo_tables")]

for d in DIRS:
    base = MANU / d
    for f in sorted(base.glob("*.csv")):
        with open(f, encoding="utf-8-sig") as fh:
            rows = list(csv.DictReader(fh))
        if not rows:
            print("\n###", d, f.name, "(empty)")
            continue
        headers = list(rows[0].keys())
        sample = {h: rows[0][h] for h in headers}
        print("\n###", d, f.name, "rows=", len(rows))
        print("HEADERS:", headers)
        print("SAMPLE :", sample)
