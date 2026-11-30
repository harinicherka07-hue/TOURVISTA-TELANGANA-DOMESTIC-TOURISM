"""
TourVista – Telangana Tourism Data Processor
Reads the Excel dataset, cleans & transforms the data, then emits data.json
"""
import json
import openpyxl

MONTH_ORDER = [
    "January","February","March","April","May","June",
    "July","August","September","October","November","December"
]

# ------------------------------------------------------------------
# District name canonical mapping
# Multiple reporting-entry spellings in the Excel → one clean label
# ------------------------------------------------------------------
CANON = {
    # Adilabad
    "Adilabad": "Adilabad",
    # Bhadradri Kothagudem
    "Bhadradri Kothagudem": "Bhadradri Kothagudem",
    "BhadradriKothagudem": "Bhadradri Kothagudem",
    # Hanumakonda
    "Hanumakonda": "Hanumakonda",
    "Hunmakonda": "Hanumakonda",
    # Hyderabad cluster – 3 label variants across years
    "Hyderabad, Ranga Reddy, Medchal & Vikarabad":
        "Hyderabad, Ranga Reddy, Medchal & Vikarabad",
    "Hyderabad, Ranga Reddy, Medchal -Malkajigiri, & Vikarabad":
        "Hyderabad, Ranga Reddy, Medchal-Malkajgiri & Vikarabad",
    "Hyderabad,Ranga Reddy,Medchal - Malkajigiri,Vikarabad":
        "Hyderabad,Ranga Reddy,Medchal-Malkajgiri,Vikarabad",
    # Jagtial
    "Jagtial": "Jagtial",
    # Jangaon (Jangann = 2023 variant)
    "Jangaon": "Jangaon",
    "Jangann": "Jangaon",
    # Jayashankar Bhupalpally
    "Jayashankar Bhoopalpally": "Jayashankar Bhoopalpally",
    "Jayashankarnhoopalpally": "Jayashankar Bhoopalpally",
    # Jogulamba Gadwal – three variants
    "Jogulamba Gadwal": "Jogulamba Gadwal",
    "JogulambaGadwaI": "Jogulamba Gadwal",
    "Jogulamha Gadwal": "Jogulamba Gadwal",
    # Kamareddy
    "Kamareddy": "Kamareddy",
    # Karimnagar
    "Karimnagar": "Karimnagar",
    # Khammam
    "Khammam": "Khammam",
    # Komaram Bheem Asifabad
    "Komaram Bheem Asifabad": "Komaram Bheem Asifabad",
    "KornaramBheentAsiTabad": "Komaram Bheem Asifabad",
    # Mahabubnagar
    "Mahbubnagar": "Mahabubnagar",
    "Mababubnagar": "Mahabubnagar",
    "Mahabubnagar": "Mahabubnagar",
    # Mahabubabad
    "Mahabubabad": "Mahabubabad",
    # Mancherial
    "Mancherial": "Mancherial",
    # Medak
    "Medak": "Medak",
    # Medchal-Malkajigiri (all blanks – skip)
    "Medchal -Malkajigiri": "Medchal-Malkajigiri",
    # Mulugu
    "Mulugu": "Mulugu",
    # Nagarkurnool
    "Nagarkurnool": "Nagarkurnool",
    # Nalgonda & Suryapet
    "Nalgonda & Suryapet": "Nalgonda & Suryapet",
    # Narayanapet
    "Narayanapet": "Narayanapet",
    # Nirmal
    "Nirmal": "Nirmal",
    # Nizamabad
    "Nizamabad": "Nizamabad",
    # Peddapalli
    "Peddapalli": "Peddapalli",
    # Rajanna Sircilla – three variants
    "Rajanna Sircilla": "Rajanna Sircilla",
    "RajannaSircilla": "Rajanna Sircilla",
    "Rajarina Sircilla": "Rajanna Sircilla",
    # Sangareddy
    "Sangareddy": "Sangareddy",
    # Siddipet
    "Siddipet": "Siddipet",
    # Wanaparthy
    "Wanaparthy": "Wanaparthy",
    # Warangal
    "Warangal": "Warangal",
    # Yadadri Bhongir
    "Yadadri Bhongir": "Yadadri Bhongir",
    "YadadriBhongir": "Yadadri Bhongir",
}

EXCEL_PATH = r"C:\Users\DELL\Downloads\domestic 22-24.xlsx"

def load_data():
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws = wb["Years as Columns"]

    # Aggregate: { district_entry: { year: { month: visitors } } }
    agg = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_dist, month, v2022, v2023, v2024 = row
        if not raw_dist or not month:
            continue
        raw_dist = str(raw_dist).strip()
        month    = str(month).strip()
        if month not in MONTH_ORDER:
            continue

        canon = CANON.get(raw_dist, raw_dist)

        if canon not in agg:
            agg[canon] = {2022: {}, 2023: {}, 2024: {}}

        def _add(year, val):
            if val is None:
                return
            try:
                v = int(float(val))
            except (ValueError, TypeError):
                return
            if v <= 0:
                return
            agg[canon][year][month] = agg[canon][year].get(month, 0) + v

        _add(2022, v2022)
        _add(2023, v2023)
        _add(2024, v2024)

    wb.close()
    return agg


def build_json(agg):
    # Flatten to list of records
    records = []
    for dist, years in agg.items():
        for year, months in years.items():
            for month, visitors in months.items():
                records.append({
                    "district": dist,
                    "month": month,
                    "year": year,
                    "visitors": visitors
                })

    # District totals per year
    dist_year = {}
    for r in records:
        key = (r["district"], r["year"])
        dist_year[key] = dist_year.get(key, 0) + r["visitors"]

    # Year totals
    year_totals = {}
    for (d, y), v in dist_year.items():
        year_totals[y] = year_totals.get(y, 0) + v

    # Monthly totals per year
    month_year = {}
    for r in records:
        key = (r["month"], r["year"])
        month_year[key] = month_year.get(key, 0) + r["visitors"]

    # District grand totals
    dist_totals = {}
    for (d, y), v in dist_year.items():
        dist_totals[d] = dist_totals.get(d, 0) + v

    # Build structured output
    districts = sorted(dist_totals.keys())
    years_list = [2022, 2023, 2024]

    # Monthly series per year
    monthly_by_year = {}
    for yr in years_list:
        monthly_by_year[str(yr)] = [
            month_year.get((m, yr), 0) for m in MONTH_ORDER
        ]

    # District-year matrix
    dist_year_matrix = {}
    for d in districts:
        dist_year_matrix[d] = {
            str(yr): dist_year.get((d, yr), 0) for yr in years_list
        }

    # Top 10 districts by total
    top10 = sorted(dist_totals.items(), key=lambda x: x[1], reverse=True)[:10]

    grand_total = sum(dist_totals.values())

    # Monthly-district table: district → year → month → visitors
    dist_month_year = {}
    for r in records:
        d, y, m, v = r["district"], r["year"], r["month"], r["visitors"]
        if d not in dist_month_year:
            dist_month_year[d] = {}
        ys = str(y)
        if ys not in dist_month_year[d]:
            dist_month_year[d][ys] = {mo: 0 for mo in MONTH_ORDER}
        dist_month_year[d][ys][m] = dist_month_year[d][ys].get(m, 0) + v

    output = {
        "grand_total": grand_total,
        "year_totals": {str(y): year_totals.get(y, 0) for y in years_list},
        "months": MONTH_ORDER,
        "monthly_by_year": monthly_by_year,
        "districts": districts,
        "district_totals": {d: dist_totals[d] for d in districts},
        "district_year_matrix": dist_year_matrix,
        "district_month_year": dist_month_year,
        "top10": [{"district": d, "total": v} for d, v in top10],
    }

    return output


if __name__ == "__main__":
    agg = load_data()
    result = build_json(agg)

    out_path = r"C:\Users\DELL\.bob\playground\tourvista\TOURVISTA_SUBMISSION\data.json"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print("=== SUMMARY ===")
    print(f"Grand Total  : {result['grand_total']:,}")
    for y, v in result['year_totals'].items():
        print(f"  {y}         : {v:,}  ({v/result['grand_total']*100:.2f}%)")
    print(f"Districts    : {len(result['districts'])}")
    print("Top 10:")
    for item in result['top10']:
        pct = item['total']/result['grand_total']*100
        print(f"  {item['district'][:45]:<45} {item['total']:>12,}  ({pct:.2f}%)")
    print(f"\ndata.json written to {out_path}")
