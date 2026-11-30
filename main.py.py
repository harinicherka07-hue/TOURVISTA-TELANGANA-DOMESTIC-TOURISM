"""
TourVista – Main Entry Point
Telangana Domestic Tourism Data Analysis and Visualization (2022–2024)

Usage:
    python main.py                  # Process data and print summary
    python main.py --export         # Process data and write data.json + tourism_data.csv

Requirements:
    pip install -r requirements.txt
"""

import sys
import os

# ── make sure process_data module is importable from same folder ──
sys.path.insert(0, os.path.dirname(__file__))

from process_data import load_data, build_json
import json
import csv

MONTH_ORDER = [
    "January","February","March","April","May","June",
    "July","August","September","October","November","December"
]

def export_csv(agg, csv_path):
    """Write a flat CSV: District, Year, Month, Visitors"""
    rows = []
    for district, years in agg.items():
        for year, months in years.items():
            for month in MONTH_ORDER:
                visitors = months.get(month, 0)
                rows.append({
                    "District": district,
                    "Year": year,
                    "Month": month,
                    "Visitors": visitors
                })
    rows.sort(key=lambda r: (r["District"], r["Year"], MONTH_ORDER.index(r["Month"])))
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["District","Year","Month","Visitors"])
        writer.writeheader()
        writer.writerows(rows)
    print(f"CSV written  : {csv_path}  ({len(rows)} rows)")

def main():
    export = "--export" in sys.argv

    print("=" * 55)
    print("  TourVista – Telangana Tourism Data Processor")
    print("=" * 55)

    print("\n[1/3] Loading Excel dataset...")
    agg = load_data()
    print(f"      Districts found: {len(agg)}")

    print("[2/3] Building aggregated dataset...")
    result = build_json(agg)

    print("\n=== SUMMARY ===")
    print(f"  Grand Total  : {result['grand_total']:,}")
    for y, v in result['year_totals'].items():
        pct = v / result['grand_total'] * 100
        print(f"  {y}         : {v:,}  ({pct:.2f}%)")
    print(f"  Districts    : {len(result['districts'])}")
    print("\n  Top 10 District Entries:")
    for item in result['top10']:
        pct = item['total'] / result['grand_total'] * 100
        print(f"    {item['district'][:42]:<42} {item['total']:>12,}  ({pct:.2f}%)")

    if export:
        print("\n[3/3] Exporting files...")
        base = os.path.dirname(__file__)
        json_path = os.path.join(base, "data.json")
        csv_path  = os.path.join(base, "tourism_data.csv")
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        print(f"JSON written : {json_path}")
        export_csv(agg, csv_path)
    else:
        print("\n  Tip: Run  python main.py --export  to save data.json and tourism_data.csv")

    print("\nDone.")

if __name__ == "__main__":
    main()
