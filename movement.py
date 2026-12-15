"""Daily ENTRADA movement synchronization with a Google Sheet."""

from __future__ import annotations

from datetime import date, datetime
import math
import numbers
from typing import Any

import pandas as pd


def _header_date(value: object) -> date | None:
    if value is None or isinstance(value, bool) or str(value).strip() == "":
        return None
    if isinstance(value, numbers.Real):
        if not math.isfinite(float(value)):
            return None
        return (pd.Timestamp("1899-12-30") + pd.to_timedelta(float(value), unit="D")).date()
    text = str(value).strip()
    for date_format in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            pass
    parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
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
    result = result.loc[result["CTE"].ne("")]
    result = result.sort_values(["DATA", "CTE"], kind="stable")
    # One CTE represents one current ENTRADA movement in this imported snapshot.
    return result.drop_duplicates("CTE", keep="last").reset_index(drop=True)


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

    # Unformatted values return real date headers as Google serial numbers,
    # avoiding locale-dependent strings such as 11/3/2026 (US) vs 03/11/2026 (BR).
    values = worksheet.get_all_values(value_render_option="UNFORMATTED_VALUE")
    if values:
        width = max(map(len, values))
        matrix = [row + [""] * (width - len(row)) for row in values]
    else:
        matrix, width = [[]], 0

    header = matrix[0]
    date_columns: dict[date, int] = {}
    for index, value in enumerate(header):
        parsed = _header_date(value)
        if parsed is not None:
            date_columns.setdefault(parsed, index)
            # Normalize old date-typed headers into unambiguous ISO text.
            header[index] = parsed.isoformat()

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

    added_by_day: dict[date, int] = {}
    moved_by_day: dict[date, int] = {}
    for record in records.itertuples(index=False):
        cte, day = str(record.CTE).strip(), record.DATA
        if not cte or day not in date_columns:
            continue
        column = date_columns[day]
        positions = [
            (row_index, column_index)
            for row_index, row in enumerate(matrix[1:], start=1)
            for column_index, value in enumerate(row)
            if str(value).strip() == cte
        ]
        target_positions = [position for position in positions if position[1] == column]
        # A CTE found under another date is corrected to the date in this import.
        # Also collapse any duplicate copies so it remains globally unique.
        for row_index, column_index in positions:
            if column_index != column or (target_positions and (row_index, column_index) != target_positions[0]):
                matrix[row_index][column_index] = ""
                if column_index != column:
                    moved_by_day[day] = moved_by_day.get(day, 0) + 1
        if target_positions:
            continue
        row_index = next(
            (index for index in range(1, len(matrix)) if not matrix[index][column]),
            len(matrix),
        )
        if row_index == len(matrix):
            matrix.append([""] * len(header))
        matrix[row_index][column] = cte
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
            day.isoformat(): len({
                str(row[index]).strip()
                for row in matrix[1:]
                for index, header_value in enumerate(matrix[0])
                if _header_date(header_value) == day and index < len(row) and str(row[index]).strip()
            })
            for day in date_columns
        },
        "added_by_day": {day.isoformat(): count for day, count in added_by_day.items()},
        "total_added": sum(added_by_day.values()),
        "total_moved": sum(moved_by_day.values()),
        "total_registered": len({
            str(value).strip()
            for row in matrix[1:]
            for value in row
            if str(value).strip()
        }),
    }
