import csv
import io
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

import pandas as pd


SCRIPT_DIR = Path(__file__).resolve().parent
API_URL = "http://api.e-stat.go.jp/rest/3.0/app/getSimpleStatsData"
STATS_DATA_ID = "0003114541"
OUTPUT_FILE = SCRIPT_DIR / "areas_2021_to_2025_yearly.xlsx"
START_YEAR = 2021
END_YEAR = 2025

AREA_CODES = [
    "28204",
    "27227",
    "28202",
    "13119",
    "12203",
    "13121",
    "28101",
    "13108",
    "28110",
]

BASE_PARAMS = {
    "lang": "J",
    "statsDataId": STATS_DATA_ID,
    "metaGetFlg": "Y",
    "cntGetFlg": "N",
    "explanationGetFlg": "Y",
    "annotationGetFlg": "Y",
    "sectionHeaderFlg": "1",
    "replaceSpChars": "0",
    "cdArea": ",".join(AREA_CODES),
    "cdTab": "18",
    "cdCat01": "12",
    "cdCat02": "13",
    "cdTimeFrom": f"{START_YEAR}000000",
    "cdTimeTo": f"{END_YEAR}000000",
}


def load_app_id(env_path=SCRIPT_DIR / ".env"):
    env_path = Path(env_path)
    if not env_path.exists():
        raise RuntimeError(f".env file was not found: {env_path}")

    for line in env_path.read_text(encoding="utf-8").splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        key, _, value = line.partition("=")
        if key.strip() in {"API_KEY", "ESTAT_APP_ID"} and value.strip():
            return value.strip()

    raise RuntimeError(f"API_KEY or ESTAT_APP_ID was not found in {env_path}")


def fetch_simple_csv(app_id):
    params = dict(BASE_PARAMS)
    params["appId"] = app_id

    url = f"{API_URL}?{urllib.parse.urlencode(params)}"
    with urllib.request.urlopen(url, timeout=60) as response:
        return response.read().decode("utf-8-sig")


def parse_value_rows(text):
    reader = csv.reader(io.StringIO(text))
    in_value_section = False
    header = None
    rows = []

    for row in reader:
        if not row:
            continue
        if row[0] == "VALUE":
            in_value_section = True
            continue
        if not in_value_section:
            continue
        if header is None:
            header = row
            continue
        rows.append(dict(zip(header, row)))

    if header is None:
        raise RuntimeError("VALUE section was not found in the e-Stat response.")

    return rows


def time_code_for_year(year):
    return f"{year}000000"


def year_label(year):
    return f"{year}年"


def export_excel(rows):
    available_df = pd.DataFrame(rows)
    if available_df.empty:
        raise RuntimeError("No rows were returned from the e-Stat API.")

    available_df["value"] = pd.to_numeric(available_df["value"], errors="coerce")
    available_df = available_df.sort_values(["area_code", "time_code"]).reset_index(drop=True)

    area_labels = (
        available_df[["area_code", "地域"]]
        .drop_duplicates()
        .set_index("area_code")["地域"]
        .to_dict()
    )
    default_values = {
        "tab_code": "18",
        "tab": "戸数・件数",
        "cat01_code": "12",
        "construction": "新設",
        "cat02_code": "13",
        "use_relationship": "貸家",
        "unit": "戸・件",
    }
    value_lookup = {
        (str(row.area_code), str(row.time_code)): row.value
        for row in available_df.itertuples(index=False)
    }

    full_rows = []
    for area_code in AREA_CODES:
        for year in range(START_YEAR, END_YEAR + 1):
            time_code = time_code_for_year(year)
            has_value = (area_code, time_code) in value_lookup
            full_rows.append(
                {
                    "area_code": area_code,
                    "area": area_labels.get(area_code, ""),
                    **default_values,
                    "time_code": time_code,
                    "year": year_label(year),
                    "value": value_lookup.get((area_code, time_code), pd.NA),
                    "unit": default_values["unit"] if has_value else "",
                    "annotation": "",
                }
            )

    df = pd.DataFrame(full_rows)
    pivot = df.pivot(index="year", columns="area", values="value")
    year_order = [year_label(year) for year in range(START_YEAR, END_YEAR + 1)]
    area_order = [area_labels.get(area_code, area_code) for area_code in AREA_CODES]
    pivot = pivot.reindex(index=year_order, columns=area_order)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="long", index=False)
        pivot.to_excel(writer, sheet_name="pivot")
        available_df.to_excel(writer, sheet_name="available_api_rows", index=False)

    return df, available_df


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

    app_id = load_app_id()
    response_text = fetch_simple_csv(app_id)
    rows = parse_value_rows(response_text)
    df, available_df = export_excel(rows)
    print(f"Exported {len(df)} rows to {OUTPUT_FILE}")
    print(f"Rows with values returned by e-Stat API: {len(available_df)}")
    print(df.pivot(index="year", columns="area", values="value").to_string())


if __name__ == "__main__":
    try:
        main()
    except urllib.error.URLError as exc:
        print(f"Network error while calling e-Stat API: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)
