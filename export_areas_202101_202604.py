import json
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

import pandas as pd


SCRIPT_DIR = Path(__file__).resolve().parent
API_URL = "https://api.e-stat.go.jp/rest/3.0/app/json/getStatsData"
STATS_DATA_ID = "0003114565"
OUTPUT_FILE = SCRIPT_DIR / "areas_202101_to_202604.xlsx"
START_MONTH = "2021-01"
END_MONTH = "2026-04"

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
    "statsDataId": STATS_DATA_ID,
    "cdArea": ",".join(AREA_CODES),
    "cdTab": "18",
    "cdCat01": "14",
    "cdCat02": "13",
    "cdTimeFrom": "2021000101",
    "cdTimeTo": "2026000404",
    "lang": "J",
    "metaGetFlg": "Y",
    "cntGetFlg": "N",
    "limit": "100000",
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


def as_list(value):
    if value is None:
        return []
    if isinstance(value, list):
        return value
    return [value]


def build_label_maps(class_inf):
    maps = {}
    for obj in as_list(class_inf.get("CLASS_OBJ")):
        class_name = obj.get("@id")
        labels = {}
        for item in as_list(obj.get("CLASS")):
            code = item.get("@code")
            label = item.get("@name")
            if code is not None and label is not None:
                labels[code] = label
        if class_name:
            maps[class_name] = labels
    return maps


def fetch_rows(app_id):
    params = dict(BASE_PARAMS)
    params["appId"] = app_id

    url = f"{API_URL}?{urllib.parse.urlencode(params)}"
    with urllib.request.urlopen(url, timeout=60) as response:
        data = json.load(response)

    response_data = data["GET_STATS_DATA"]
    result = response_data["RESULT"]
    if int(result["STATUS"]) != 0:
        raise RuntimeError(result["ERROR_MSG"])

    statistical_data = response_data["STATISTICAL_DATA"]
    label_maps = build_label_maps(statistical_data.get("CLASS_INF", {}))
    values = as_list(statistical_data.get("DATA_INF", {}).get("VALUE"))

    rows = []
    for value in values:
        area_code = value.get("@area")
        time_code = value.get("@time")
        rows.append(
            {
                "area_code": area_code,
                "area": label_maps.get("area", {}).get(area_code, ""),
                "tab_code": value.get("@tab"),
                "tab": label_maps.get("tab", {}).get(value.get("@tab"), ""),
                "cat01_code": value.get("@cat01"),
                "building_type": label_maps.get("cat01", {}).get(value.get("@cat01"), ""),
                "cat02_code": value.get("@cat02"),
                "construction_housing_type": label_maps.get("cat02", {}).get(value.get("@cat02"), ""),
                "time_code": time_code,
                "month": label_maps.get("time", {}).get(time_code, ""),
                "value": pd.to_numeric(value.get("$"), errors="coerce"),
                "unit": value.get("@unit", ""),
                "annotation": value.get("@annotation", ""),
            }
        )
    return rows


def time_code_for_period(period):
    return f"{period.year}00{period.month:02d}{period.month:02d}"


def month_label_for_period(period):
    return f"{period.year}年{period.month}月"


def export_excel(rows):
    available_df = pd.DataFrame(rows)
    if available_df.empty:
        raise RuntimeError("No rows were returned from the e-Stat API.")

    available_df = available_df.sort_values(["area_code", "time_code"]).reset_index(drop=True)

    area_labels = (
        available_df[["area_code", "area"]]
        .drop_duplicates()
        .set_index("area_code")["area"]
        .to_dict()
    )
    default_values = {
        "tab_code": available_df["tab_code"].dropna().iloc[0],
        "tab": available_df["tab"].dropna().iloc[0],
        "cat01_code": available_df["cat01_code"].dropna().iloc[0],
        "building_type": available_df["building_type"].dropna().iloc[0],
        "cat02_code": available_df["cat02_code"].dropna().iloc[0],
        "construction_housing_type": available_df["construction_housing_type"].dropna().iloc[0],
        "unit": available_df["unit"].dropna().iloc[0],
    }
    value_lookup = {
        (str(row.area_code), str(row.time_code)): row.value
        for row in available_df.itertuples(index=False)
    }

    full_rows = []
    for area_code in AREA_CODES:
        for period in pd.period_range(START_MONTH, END_MONTH, freq="M"):
            time_code = time_code_for_period(period)
            full_rows.append(
                {
                    "area_code": area_code,
                    "area": area_labels.get(area_code, ""),
                    **default_values,
                    "time_code": time_code,
                    "month": month_label_for_period(period),
                    "value": value_lookup.get((area_code, time_code), pd.NA),
                    "unit": default_values["unit"] if (area_code, time_code) in value_lookup else "",
                    "annotation": "",
                }
            )

    df = pd.DataFrame(full_rows)
    pivot = df.pivot(index="month", columns="area", values="value")
    month_order = [month_label_for_period(period) for period in pd.period_range(START_MONTH, END_MONTH, freq="M")]
    area_order = [area_labels.get(area_code, area_code) for area_code in AREA_CODES]
    pivot = pivot.reindex(index=month_order, columns=area_order)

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
    rows = fetch_rows(app_id)
    df, available_df = export_excel(rows)
    print(f"Exported {len(df)} rows to {OUTPUT_FILE}")
    print(f"Rows with values returned by e-Stat API: {len(available_df)}")


if __name__ == "__main__":
    try:
        main()
    except urllib.error.URLError as exc:
        print(f"Network error while calling e-Stat API: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)
