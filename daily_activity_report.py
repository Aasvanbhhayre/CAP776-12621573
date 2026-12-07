import math
import sys
from datetime import date, datetime
from pathlib import Path
from statistics import mean

import openpyxl


import utils.transport
import utils.session
def clean_header(value):
    if value is None:
        return ""
    value = str(value).strip().lower().replace("\n", " ").replace("_", " ")
    return " ".join(value.split()).split("(")[0].strip()


def clean_choice(value):
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())


def number_from_cell(value, row_number, field):
    if value in (None, ""):
        return 0.0
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(
            f"Row {row_number}: '{field}' must be numeric, but found {value!r}."
        )
    if not math.isfinite(float(value)):
        raise ValueError(f"Row {row_number}: invalid number in '{field}'.")
    return float(value)


def correlation(first, second):
    if len(first) != len(second) or len(first) < 2:
        return None

    first_mean = mean(first)
    second_mean = mean(second)
    numerator = sum(
        (a - first_mean) * (b - second_mean)
        for a, b in zip(first, second)
    )
    first_total = sum((a - first_mean) ** 2 for a in first)
    second_total = sum((b - second_mean) ** 2 for b in second)
    denominator = math.sqrt(first_total * second_total)

    if denominator == 0:
        return None
    return numerator / denominator


def calculate_activity(filename="12621573.xlsx", sheet_name="Daily Log"):
    path = Path(filename)
    if not path.is_file():
        raise FileNotFoundError(
            f"Could not find '{path}'. Keep it in this folder or provide its full path."
        )

    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)

    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"Worksheet '{sheet_name}' was not found. "
                f"Available sheets: {', '.join(workbook.sheetnames)}"
            )

        sheet = workbook[sheet_name]
        headers = {}

        for column in range(1, sheet.max_column + 1):
            name = clean_header(sheet.cell(5, column).value)
            if name:
                headers[name] = column

        required = [
            "date", "sleep", "fitness", "study", "coding", "class",
            "other activities", "day's feeling", "satisfaction level", "energy level"
        ]
        missing = [name for name in required if name not in headers]
        if missing:
            raise ValueError(
                "Missing required column(s) in row 5: " + ", ".join(missing)
            )

        feeling_scores = {
            "excellent": 5, "good": 4, "neutral": 3, "low": 2, "stressed": 1
        }
        satisfaction_scores = {
            "very satisfied": 5, "satisfied": 4, "neutral": 3,
            "unsatisfied": 2, "very unsatisfied": 1
        }
        energy_scores = {"high": 3, "medium": 2, "low": 1}

        records = []
        activity_columns = {
            "sleep": "sleep",
            "fitness": "fitness",
            "study": "study",
            "coding": "coding",
            "class": "class",
            "other activities": "other"
        }

        for row_number in range(6, sheet.max_row + 1):
            raw_date = sheet.cell(row_number, headers["date"]).value
            if raw_date in (None, ""):
                continue
            if not isinstance(raw_date, (datetime, date)):
                raise ValueError(
                    f"Row {row_number}: the date cell is not a valid Excel date."
                )

            record = {
                "date": raw_date.date() if isinstance(raw_date, datetime) else raw_date
            }

            for column_name, field_name in activity_columns.items():
                value = sheet.cell(row_number, headers[column_name]).value
                record[field_name] = number_from_cell(
                    value, row_number, column_name
                )

            record["total_tracked"] = sum(
                record[field]
                for field in ("sleep", "fitness", "study", "coding", "class", "other")
            )
            record["free"] = 1440 - record["total_tracked"]

            feeling = clean_choice(
                sheet.cell(row_number, headers["day's feeling"]).value
            )
            satisfaction = clean_choice(
                sheet.cell(row_number, headers["satisfaction level"]).value
            )
            energy = clean_choice(
                sheet.cell(row_number, headers["energy level"]).value
            )

            record["feeling_score"] = feeling_scores.get(feeling, 0)
            record["satisfaction_score"] = satisfaction_scores.get(satisfaction, 0)
            record["energy_score"] = energy_scores.get(energy, 0)
            record["ei_daily"] = (
                record["feeling_score"]
                + record["satisfaction_score"]
                + record["energy_score"]
            ) / 3

            records.append(record)

        if not records:
            raise ValueError("No dated records were found from row 6 onward.")

        records.sort(key=lambda item: item["date"])
        count = len(records)
        first_date = records[0]["date"]
        last_date = records[-1]["date"]
        calendar_days = (last_date - first_date).days + 1

        def average(field):
            return sum(record[field] for record in records) / count

        tpi = average("coding")
        study_average = average("study")
        class_average = average("class")
        aai = study_average + class_average
        phai = average("fitness")
        sri = average("sleep")
        tui = average("total_tracked")
        abi = average("free")
        ei = average("ei_daily")
        dci = count / calendar_days * 100

        pai = (
            0.15 * tpi
            + 0.20 * aai
            + 0.15 * phai
            + 0.20 * sri
            + 0.15 * tui
            + 0.10 * ei
            + 0.05 * dci
        )

        relationships = {
            "Sleep ↔ Energy": correlation(
                [record["sleep"] for record in records],
                [record["energy_score"] for record in records]
            ),
            "Study ↔ Satisfaction": correlation(
                [record["study"] for record in records],
                [record["satisfaction_score"] for record in records]
            ),
            "Coding ↔ Energy": correlation(
                [record["coding"] for record in records],
                [record["energy_score"] for record in records]
            )
        }

        averages = {
            "Sleep": average("sleep"),
            "Fitness": average("fitness"),
            "Study": study_average,
            "Coding": tpi,
            "Class": class_average,
            "Other Activities": average("other"),
            "Total Tracked": tui,
            "Free / Unaccounted": abi
        }

        return {
            "student": sheet["B2"].value,
            "registration": sheet["F2"].value,
            "records": records,
            "first_date": first_date,
            "last_date": last_date,
            "calendar_days": calendar_days,
            "missing_dates": calendar_days - count,
            "count": count,
            "indices": {
                "PAI": pai,
                "TPI": tpi,
                "AAI": aai,
                "PhAI": phai,
                "SRI": sri,
                "ABI": abi,
                "TUI": tui,
                "EI": ei,
                "DCI": dci
            },
            "averages": averages,
            "relationships": relationships
        }
    finally:
        workbook.close()


def show_results(result):
    print("\nCAP776 - PERSONAL ACTIVITY ANALYSIS")
    print(f"Student: {result['student']}")
    print(f"Registration: {result['registration']}")
    print(f"Valid records: {result['count']}")
    print(
        f"Date range: {result['first_date']} to {result['last_date']} "
        f"({result['calendar_days']} calendar days)"
    )
    print(f"Missing dates within range: {result['missing_dates']}")

    print("\nActivity indices")
    for name, value in result["indices"].items():
        suffix = "%" if name == "DCI" else ""
        print(f"{name}: {value:.2f}{suffix}")

    print("\nDaily averages")
    for name, value in result["averages"].items():
        print(f"{name}: {value:.2f} minutes/day ({value / 60:.2f} hours/day)")

    print("\nRelationships")
    for name, value in result["relationships"].items():
        output = "undefined" if value is None else f"{value:.2f}"
        print(f"{name}: r = {output}")

    print("\nDaily record audit")
    print("Date         Sleep  Fitness  Study  Coding  Class  Other  Tracked  Free")
    for record in result["records"]:
        print(
            f"{record['date']}  {record['sleep']:5.0f}  {record['fitness']:7.0f}  "
            f"{record['study']:5.0f}  {record['coding']:6.0f}  "
            f"{record['class']:5.0f}  {record['other']:5.0f}  "
            f"{record['total_tracked']:7.0f}  {record['free']:4.0f}"
        )


if __name__ == "__main__":
    filename = sys.argv[1] if len(sys.argv) > 1 else "12621573.xlsx"
    sheet_name = sys.argv[2] if len(sys.argv) > 2 else "Daily Log"

    try:
        results = calculate_activity(filename, sheet_name)
        show_results(results)
    except (FileNotFoundError, ValueError, KeyError) as error:
        print(f"Error: {error}", file=sys.stderr)
        sys.exit(1)
