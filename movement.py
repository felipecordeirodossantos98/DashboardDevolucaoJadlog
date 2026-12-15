"""Daily ENTRADA movement synchronization with a Google Sheet."""

from __future__ import annotations

from datetime import date
from typing import Any

import pandas as pd


def _header_date(value: object) -> date | None:
    if value is None or str(value).strip() == "":
        return None
    parsed = pd.to_datetime(str(value).strip(), dayfirst=True, errors="coerce")
    return None if pd.isna(parsed) else parsed.date()


def _a1_column(index: int) -> str:
    """Convert a zero-based column index to an A1 column label."""
    result = ""
    number = index + 1
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def movement_records(frame: pd.DataFrame) -> pd.DataFrame:
    """Select ENTRADA CTEs and their last-status dates, one record per CTE/day."""
    if "STATUS_ATUAL" not in frame or "CTE" not in frame:
        raise ValueError("A base precisa conter STATUS_ATUAL e CTE.")
    date_column = "DATA_ULTIMA_DATA" if "DATA_ULTIMA_DATA" in frame else "DATA_EVENTO"
    if date_column not in frame:
        raise ValueError("A base precisa conter DATA_ULTIMA_DATA.")
    result = frame.loc[
        frame["STATUS_ATUAL"].astype("string").str.strip().str.upper().eq("ENTRADA"),
        ["CTE", date_column],
    ].copy()
    result.columns = ["CTE", "DATA"]
    result["CTE"] = result["CTE"].astype("string").str.strip()
    result["DATA"] = pd.to_datetime(result["DATA"], errors="coerce").dt.date
    result = result.dropna(subset=["CTE", "DATA"])
    result = result.loc[result["CTE"].ne("")].drop_duplicates(["DATA", "CTE"])
    return result.sort_values(["DATA", "CTE"], kind="stable").reset_index(drop=True)


def sync_daily_movement(
    records: pd.DataFrame,
    *,
    spreadsheet_id: str,
    worksheet_name: str,
    service_account: dict[str, Any],
) -> dict[str, Any]:
    """Append new CTEs under their date headers, keeping each CTE globally unique."""
    import gspread

    client = gspread.service_account_from_dict(service_account)
    sheet = client.open_by_key(spreadsheet_id)
    try:
        worksheet = sheet.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        worksheet = sheet.add_worksheet(title=worksheet_name, rows=1000, cols=30)

    values = worksheet.get_all_values()
    if values:
        width = max(map(len, values))
        matrix = [row + [""] * (width - len(row)) for row in values]
    else:
        matrix, width = [[]], 0

    header = matrix[0]
    date_columns: dict[date, int] = {}
    for index, value in enumerate(header):
        parsed = _header_date(value)
        if parsed is not None and parsed not in date_columns:
            date_columns[parsed] = index

    incoming_dates = sorted(set(records["DATA"].dropna()))
    for day in incoming_dates:
        if day not in date_columns:
            index = len(header)
            if index >= worksheet.col_count:
                worksheet.add_cols(max(1, index + 1 - worksheet.col_count))
            header.append(day.strftime("%Y-%m-%d"))
            date_columns[day] = index
            for row in matrix[1:]:
                row.append("")

    globally_seen = {
        str(value).strip()
        for row in matrix[1:]
        for value in row
        if str(value).strip()
    }
    added_by_day: dict[date, int] = {}
    for record in records.itertuples(index=False):
        cte, day = str(record.CTE).strip(), record.DATA
        if not cte or day not in date_columns or cte in globally_seen:
            continue
        column = date_columns[day]
        row_index = next(
            (index for index in range(1, len(matrix)) if not matrix[index][column]),
            len(matrix),
        )
        if row_index == len(matrix):
            matrix.append([""] * len(header))
        matrix[row_index][column] = cte
        globally_seen.add(cte)
        added_by_day[day] = added_by_day.get(day, 0) + 1

    if matrix and any(matrix):
        required_cols = max(len(row) for row in matrix)
        if required_cols > worksheet.col_count:
            worksheet.add_cols(required_cols - worksheet.col_count)
        worksheet.update(
            range_name=f"A1:{_a1_column(required_cols - 1)}{len(matrix)}",
            values=matrix,
            value_input_option="RAW",
        )

    return {
        "daily_counts": {
            day.isoformat(): sum(
                1 for row in matrix[1:] if len(row) > date_columns[day] and row[date_columns[day]]
            )
            for day in date_columns
        },
        "added_by_day": {day.isoformat(): count for day, count in added_by_day.items()},
        "total_added": sum(added_by_day.values()),
        "total_registered": len(globally_seen),
    }
