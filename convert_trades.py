import calendar
import csv
import re
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Border, Font, PatternFill, Side


ROOT = Path(__file__).resolve().parent
IMPORTS_DIR = ROOT / "imports"
CONVERTED_DIR = ROOT / "converted"
LOCAL_TIMEZONE = ZoneInfo("America/New_York")

HEADERS = [
    "Ticket #",
    "Symbol",
    "Direction",
    "Contracts",
    "Open Time",
    "Open Price",
    "Close Time",
    "Close Price",
    "Duration",
    "PnL",
    "Commission",
    "Total PnL",
    "Daily Total PnL",
]

CURRENCY_FORMAT = '$#,##0.00;($#,##0.00);$0.00'
DATETIME_FORMAT = "yyyy/mm/dd hh:mm:ss"
TRADING_DAY_START = time(18, 0)
OUTLINE_BORDER = Side(style="thin", color="FF000000")
DAILY_BREAKDOWN_SUFFIX = " Daily Breakdown"


def normalized_key(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


def find_value(row: dict[str, str], *names: str, default: str | None = None) -> str | None:
    normalized_row = {normalized_key(key): value for key, value in row.items() if key}
    for name in names:
        value = normalized_row.get(normalized_key(name))
        if value is not None and value.strip():
            return value.strip()
    return default


def parse_timestamp(value: str) -> datetime:
    text = value.strip()
    try:
        parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        try:
            parsed = datetime.strptime(text, "%m/%d/%Y %H:%M:%S")
        except ValueError:
            parsed = datetime.strptime(text, "%d-%m-%Y, %H:%M:%S")

    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def excel_local_time(value: datetime) -> datetime:
    return value.astimezone(LOCAL_TIMEZONE).replace(tzinfo=None)


def parse_amount(value: str | None, *, default: Decimal | None = None) -> Decimal:
    if value is None or not value.strip():
        if default is not None:
            return default
        raise ValueError("A required monetary value is missing")

    text = value.strip().replace("$", "").replace(",", "")
    is_parenthesized = text.startswith("(") and text.endswith(")")
    if is_parenthesized:
        text = text[1:-1].strip()
    try:
        amount = Decimal(text)
    except InvalidOperation as error:
        raise ValueError(f"Invalid monetary value: {value!r}") from error
    return -amount if is_parenthesized else amount


def required(row: dict[str, str], *names: str) -> str:
    value = find_value(row, *names)
    if value is None:
        raise ValueError(f"Missing required field: {names[0]}")
    return value


def trade_values(row: dict[str, str], row_number: int) -> list[object]:
    buy_timestamp = find_value(row, "boughtTimestamp", "Buy Time", "Buy Timestamp")
    sell_timestamp = find_value(row, "soldTimestamp", "Sell Time", "Sell Timestamp")

    open_time_value = find_value(row, "Open Time")
    close_time_value = find_value(row, "Close Time")
    if open_time_value is not None and close_time_value is not None:
        open_utc = parse_timestamp(open_time_value)
        close_utc = parse_timestamp(close_time_value)
    elif buy_timestamp is not None and sell_timestamp is not None:
        buy_utc = parse_timestamp(buy_timestamp)
        sell_utc = parse_timestamp(sell_timestamp)
        open_utc, close_utc = sorted((buy_utc, sell_utc))
    elif open_time_value is not None and close_time_value is None:
        raise ValueError("Missing Close Time")
    else:
        raise ValueError("Missing Open/Close Time or boughtTimestamp/soldTimestamp fields")

    side = find_value(row, "Side", "Direction")
    if side is not None:
        normalized_side = side.strip().upper()
        if normalized_side == "BUY":
            direction = "Long"
        elif normalized_side == "SELL":
            direction = "Short"
        else:
            raise ValueError(f"Unsupported Side value on row {row_number}: {side!r}")
    elif buy_timestamp is not None and sell_timestamp is not None:
        direction = "Long" if parse_timestamp(buy_timestamp) < parse_timestamp(sell_timestamp) else "Short"
    else:
        direction = "Long" if open_utc <= close_utc else "Short"

    open_price = find_value(row, "Open Price")
    close_price = find_value(row, "Close Price")
    if open_price is None or close_price is None:
        buy_price = required(row, "buyPrice", "Buy Price")
        sell_price = required(row, "sellPrice", "Sell Price")
        if direction == "Long":
            open_price = open_price or buy_price
            close_price = close_price or sell_price
        else:
            open_price = open_price or sell_price
            close_price = close_price or buy_price

    commission = -abs(parse_amount(find_value(row, "Commission", "Commissions"), default=Decimal("0")))
    pnl = parse_amount(find_value(row, "PnL", "pnl"))
    ticket = find_value(row, "Ticket #", "Ticket", "buyFillId", "Buy Fill ID", default=str(row_number))

    return [
        ticket,
        required(row, "Symbol", "symbol"),
        direction,
        int(Decimal(required(row, "Contracts", "Lots", "qty", "Quantity"))),
        excel_local_time(open_utc),
        float(parse_amount(open_price)),
        excel_local_time(close_utc),
        float(parse_amount(close_price)),
        abs((close_utc - open_utc).total_seconds()),
        float(pnl),
        float(commission),
    ]


def autosize_columns(worksheet) -> None:
    for cells in worksheet.columns:
        column_letter = cells[0].column_letter
        max_length = max(len(str(cell.value or "")) for cell in cells)
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 40)


def apply_trade_row_formatting(worksheet, excel_row: int) -> None:
    worksheet.cell(excel_row, 5).number_format = DATETIME_FORMAT
    worksheet.cell(excel_row, 7).number_format = DATETIME_FORMAT
    for column in (6, 8, 10, 11, 12):
        worksheet.cell(excel_row, column).number_format = CURRENCY_FORMAT
    if worksheet.cell(excel_row, 9).value < 10:
        worksheet.cell(excel_row, 9).fill = PatternFill(fill_type="solid", fgColor="FFFF00")


def trading_day(open_time: datetime) -> date:
    day = open_time.date()
    return day + timedelta(days=1) if open_time.time() >= TRADING_DAY_START else day


def apply_outline_border(
    worksheet,
    start_row: int,
    end_row: int,
    start_column: int,
    end_column: int,
) -> None:
    for row in range(start_row, end_row + 1):
        for column in range(start_column, end_column + 1):
            worksheet.cell(row, column).border = Border(
                left=OUTLINE_BORDER if column == start_column else None,
                right=OUTLINE_BORDER if column == end_column else None,
                top=OUTLINE_BORDER if row == start_row else None,
                bottom=OUTLINE_BORDER if row == end_row else None,
            )


def apply_trading_day_formatting(worksheet, first_trade_row: int, last_trade_row: int) -> None:
    for row in range(first_trade_row, last_trade_row + 1):
        for column in range(1, len(HEADERS) + 1):
            worksheet.cell(row, column).border = Border()

    group_start = first_trade_row
    group_day = trading_day(worksheet.cell(group_start, 5).value)
    for row in range(first_trade_row + 1, last_trade_row + 1):
        row_day = trading_day(worksheet.cell(row, 5).value)
        if row_day == group_day:
            continue

        worksheet.cell(row - 1, 13, f"=SUM(L{group_start}:L{row - 1})")
        worksheet.cell(row - 1, 13).number_format = CURRENCY_FORMAT
        apply_outline_border(worksheet, group_start, row - 1, 1, len(HEADERS))
        group_start = row
        group_day = row_day

    worksheet.cell(last_trade_row, 13, f"=SUM(L{group_start}:L{last_trade_row})")
    worksheet.cell(last_trade_row, 13).number_format = CURRENCY_FORMAT
    apply_outline_border(worksheet, group_start, last_trade_row, 1, len(HEADERS))


def create_daily_breakdown_worksheet(workbook: Workbook, account_worksheet):
    title_prefix = account_worksheet.title[: 31 - len(DAILY_BREAKDOWN_SUFFIX)]
    breakdown_title = f"{title_prefix}{DAILY_BREAKDOWN_SUFFIX}"
    if breakdown_title == account_worksheet.title:
        raise ValueError(
            f"Daily breakdown name conflicts with account worksheet {breakdown_title!r}"
        )
    if breakdown_title in workbook.sheetnames:
        breakdown = workbook[breakdown_title]
        if breakdown.cell(1, 1).value not in (None, "Week", "Monday"):
            raise ValueError(f"Daily breakdown name conflicts with worksheet {breakdown_title!r}")
        breakdown.delete_rows(1, breakdown.max_row)
    else:
        breakdown = workbook.create_sheet(breakdown_title)

    total_row = next(
        (
            row
            for row in range(2, account_worksheet.max_row + 1)
            if account_worksheet.cell(row, 1).value == "Total:"
        ),
        None,
    )
    if total_row is None:
        raise ValueError(f"Missing Total row in account worksheet {account_worksheet.title!r}")

    daily_total_rows: dict[date, list[int]] = {}
    if total_row > 2:
        group_start = 2
        group_day = trading_day(account_worksheet.cell(group_start, 5).value)
        for row in range(group_start + 1, total_row):
            row_day = trading_day(account_worksheet.cell(row, 5).value)
            if row_day == group_day:
                continue
            daily_total_rows.setdefault(group_day, []).append(row - 1)
            group_start = row
            group_day = row_day
        daily_total_rows.setdefault(group_day, []).append(total_row - 1)

    breakdown_headers = [
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Weekly PnL",
        "Monthly PnL",
    ]
    breakdown.append(breakdown_headers)
    breakdown.freeze_panes = "A2"
    header_font = Font(bold=True)
    for cell in breakdown[1]:
        cell.font = header_font

    if daily_total_rows:
        escaped_name = account_worksheet.title.replace("'", "''")
        start_week = min(daily_total_rows) - timedelta(days=min(daily_total_rows).weekday())
        last_day = max(daily_total_rows)
        month_end = date(
            last_day.year,
            last_day.month,
            calendar.monthrange(last_day.year, last_day.month)[1],
        )
        end_week = month_end - timedelta(days=month_end.weekday())
        week_rows: dict[date, int] = {}
        daily_cells: dict[date, str] = {}

        week_start = start_week
        while week_start <= end_week:
            date_row = breakdown.max_row + 1
            pnl_row = date_row + 1
            week_rows[week_start] = pnl_row
            breakdown.append([None] * 7)
            breakdown.append([None] * 7)
            for weekday in range(5):
                day = week_start + timedelta(days=weekday)
                column = weekday + 1
                date_cell = breakdown.cell(date_row, column, day)
                date_cell.number_format = "m/d/yyyy"
                date_cell.font = header_font
                if day in daily_total_rows:
                    references = ", ".join(
                        f"'{escaped_name}'!M{row}" for row in daily_total_rows[day]
                    )
                    breakdown.cell(pnl_row, column, f"=SUM({references})")
                else:
                    breakdown.cell(pnl_row, column, 0)
                breakdown.cell(pnl_row, column).number_format = CURRENCY_FORMAT
                daily_cells[day] = breakdown.cell(pnl_row, column).coordinate
                apply_outline_border(breakdown, date_row, pnl_row, column, column)

            breakdown.conditional_formatting.add(
                f"A{pnl_row}:E{pnl_row}",
                CellIsRule(
                    operator="greaterThan",
                    formula=["0"],
                    font=Font(color="FFFFFFFF"),
                    fill=PatternFill(fill_type="solid", fgColor="FF008000"),
                ),
            )
            breakdown.conditional_formatting.add(
                f"A{pnl_row}:E{pnl_row}",
                CellIsRule(
                    operator="lessThan",
                    formula=["0"],
                    font=Font(color="FFFFFFFF"),
                    fill=PatternFill(fill_type="solid", fgColor="FFFF0000"),
                ),
            )

            weekly_cells = [
                daily_cells[week_start + timedelta(days=weekday)]
                for weekday in range(5)
            ]
            weekend_references = [
                f"'{escaped_name}'!M{row}"
                for day in (week_start + timedelta(days=5), week_start + timedelta(days=6))
                for row in daily_total_rows.get(day, [])
            ]
            weekly_references = [*weekly_cells, *weekend_references]
            breakdown.cell(pnl_row, 6, f"=SUM({', '.join(weekly_references)})")
            breakdown.cell(pnl_row, 6).number_format = CURRENCY_FORMAT
            week_start += timedelta(days=7)

        month_days: dict[tuple[int, int], list[str]] = {}
        for day, rows in daily_total_rows.items():
            month_key = (day.year, day.month)
            if day.weekday() < 5:
                month_days.setdefault(month_key, []).append(daily_cells[day])
            else:
                month_days.setdefault(month_key, []).extend(
                    f"'{escaped_name}'!M{row}" for row in rows
                )

        for (year, month), references in month_days.items():
            month_end = date(year, month, calendar.monthrange(year, month)[1])
            final_week = month_end - timedelta(days=month_end.weekday())
            pnl_row = week_rows[final_week]
            breakdown.cell(pnl_row, 7, f"=SUM({', '.join(references)})")
            breakdown.cell(pnl_row, 7).number_format = CURRENCY_FORMAT

    for column in ("A", "B", "C", "D", "E"):
        breakdown.column_dimensions[column].width = 14
    breakdown.column_dimensions["F"].width = 16
    breakdown.column_dimensions["G"].width = 16
    return breakdown


def trade_key(values: list[object]) -> tuple[object, ...]:
    ticket = str(values[0]).strip()
    return ("ticket", ticket) if ticket else ("trade", *values[1:])


def update_trade_worksheet(workbook: Workbook, csv_path: Path) -> tuple[object, int, int]:
    sheet_name = csv_path.stem.removeprefix("Trade-History-")[:31]
    legacy_sheet_name = csv_path.name[:31]
    if sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        existing_headers = [worksheet.cell(1, column).value for column in range(1, len(HEADERS))]
        daily_header = worksheet.cell(1, len(HEADERS)).value
        if existing_headers != HEADERS[:-1] or daily_header not in (None, HEADERS[-1]):
            raise ValueError(f"Unexpected headers in worksheet {sheet_name!r}")
    elif legacy_sheet_name in workbook.sheetnames:
        worksheet = workbook[legacy_sheet_name]
        worksheet.title = sheet_name
        existing_headers = [worksheet.cell(1, column).value for column in range(1, len(HEADERS))]
        daily_header = worksheet.cell(1, len(HEADERS)).value
        if existing_headers != HEADERS[:-1] or daily_header not in (None, HEADERS[-1]):
            raise ValueError(f"Unexpected headers in worksheet {sheet_name!r}")
    else:
        worksheet = workbook.create_sheet(sheet_name)
        worksheet.append(HEADERS)

    worksheet.cell(1, len(HEADERS), HEADERS[-1])
    worksheet.freeze_panes = "A2"
    header_font = Font(bold=True)
    for cell in worksheet[1]:
        cell.font = header_font

    total_row = next(
        (row for row in range(2, worksheet.max_row + 1) if worksheet.cell(row, 1).value == "Total:"),
        worksheet.max_row + 1,
    )
    trade_rows = [
        [worksheet.cell(row, column).value for column in range(1, 12)]
        for row in range(2, total_row)
    ]
    for values in trade_rows:
        values[10] = -abs(float(values[10]))
    existing_keys = {trade_key(values) for values in trade_rows}

    new_trades: list[list[object]] = []
    with csv_path.open("r", newline="", encoding="utf-8-sig") as source:
        reader = csv.DictReader(source)
        for row_number, row in enumerate(reader, start=1):
            values = trade_values(row, row_number)
            key = trade_key(values)
            if key in existing_keys:
                continue
            existing_keys.add(key)
            new_trades.append(values)

    trade_rows.extend(new_trades)

    if total_row <= worksheet.max_row:
        worksheet.delete_rows(total_row)

    existing_trade_count = len(trade_rows) - len(new_trades)
    if existing_trade_count:
        worksheet.delete_rows(2, existing_trade_count)
    if trade_rows:
        trade_rows.sort(key=lambda values: values[4])

    for values in trade_rows:
        worksheet.append(values + [None, None])
        excel_row = worksheet.max_row
        worksheet.cell(excel_row, 12, f"=SUM(J{excel_row}:K{excel_row})")
        apply_trade_row_formatting(worksheet, excel_row)

    total_row = worksheet.max_row + 1
    worksheet.cell(total_row, 1, "Total:")
    worksheet.cell(total_row, 10, f"=SUM(J2:J{total_row - 1})")
    worksheet.cell(total_row, 11, f"=SUM(K2:K{total_row - 1})")
    worksheet.cell(total_row, 12, f"=SUM(L2:L{total_row - 1})")
    if trade_rows:
        apply_trading_day_formatting(worksheet, 2, total_row - 1)
    worksheet.cell(total_row, 13, f"=SUM(M2:M{total_row - 1})")
    worksheet.cell(total_row, 1).font = header_font
    worksheet.cell(total_row, 10).font = header_font
    worksheet.cell(total_row, 11).font = header_font
    worksheet.cell(total_row, 12).font = header_font
    worksheet.cell(total_row, 10).number_format = CURRENCY_FORMAT
    worksheet.cell(total_row, 11).number_format = CURRENCY_FORMAT
    worksheet.cell(total_row, 12).number_format = CURRENCY_FORMAT
    worksheet.cell(total_row, 13).font = header_font
    worksheet.cell(total_row, 13).number_format = CURRENCY_FORMAT
    apply_outline_border(worksheet, 1, 1, 1, len(HEADERS))
    for column in range(1, len(HEADERS) + 1):
        worksheet.cell(total_row, column).border = Border()
    apply_outline_border(worksheet, total_row, total_row, 1, len(HEADERS))

    autosize_columns(worksheet)
    return worksheet, total_row, len(new_trades)


def main() -> None:
    csv_files = sorted(IMPORTS_DIR.glob("*.csv"))
    output_path = CONVERTED_DIR / "top_one_futures_trade_history.xlsx"
    if not csv_files and not output_path.exists():
        raise SystemExit(f"No CSV files found in {IMPORTS_DIR}")

    if output_path.exists():
        workbook = load_workbook(output_path)
    else:
        workbook = Workbook()

    if "Summary" in workbook.sheetnames:
        summary = workbook["Summary"]
    else:
        summary = workbook.create_sheet("Summary", 0)
    if workbook.worksheets[0] is not summary:
        workbook._sheets.remove(summary)
        workbook._sheets.insert(0, summary)

    if summary.max_row:
        summary.delete_rows(1, summary.max_row)
    summary_headers = [
        "Account",
        "Status",
        "Total PnL",
        "Successful Trades",
        "Failed Trades",
        "Win Percentage",
        "Remaining Amount Until Funding",
    ]
    summary.append(summary_headers)
    summary.freeze_panes = "A2"
    header_font = Font(bold=True)
    for cell in summary[1]:
        cell.font = header_font

    accounts = []
    daily_breakdowns = {}
    for csv_path in csv_files:
        worksheet, _, new_count = update_trade_worksheet(workbook, csv_path)
        daily_breakdown = create_daily_breakdown_worksheet(workbook, worksheet)
        daily_breakdowns[worksheet.title] = daily_breakdown
        status = (
            "Inactive"
            if re.search(r"\binactive\b", csv_path.name, re.IGNORECASE)
            else "Active"
        )
        accounts.append((worksheet, status))
        print(f"{worksheet.title}: added {new_count} new trades")

    accounts.sort(
        key=lambda account: (
            account[1],
            account[0].title.casefold(),
        )
    )
    daily_breakdown_titles = {sheet.title for sheet in daily_breakdowns.values()}
    for worksheet, status in accounts:
        summary_row = summary.max_row + 1
        escaped_name = worksheet.title.replace("'", "''")
        account_total_row = next(
            (
                row
                for row in range(2, worksheet.max_row + 1)
                if worksheet.cell(row, 1).value == "Total:"
            ),
            None,
        )
        if account_total_row is None:
            raise ValueError(f"Missing Total row in account worksheet {worksheet.title!r}")
        pnl_range = f"'{escaped_name}'!L2:L{account_total_row - 1}"
        win_percentage_formula = (
            f"=IF(SUM(D{summary_row}:E{summary_row})=0,0,"
            f"D{summary_row}/SUM(D{summary_row}:E{summary_row}))"
        )
        summary.append(
            [
                worksheet.title,
                status,
                f"='{escaped_name}'!L{account_total_row}",
                f'=COUNTIF({pnl_range},">0")',
                f'=COUNTIF({pnl_range},"<0")',
                win_percentage_formula,
                f"=3000-C{summary_row}",
            ]
        )
        summary.cell(summary_row, 3).number_format = CURRENCY_FORMAT
        summary.cell(summary_row, 4).number_format = "0"
        summary.cell(summary_row, 5).number_format = "0"
        summary.cell(summary_row, 6).number_format = "0.00%"
        summary.cell(summary_row, 7).number_format = CURRENCY_FORMAT

    summary_total_row = summary.max_row + 1
    summary.cell(summary_total_row, 1, "Total:")
    summary.cell(summary_total_row, 3, f"=SUM(C2:C{summary_total_row - 1})")
    summary.cell(summary_total_row, 4, f"=SUM(D2:D{summary_total_row - 1})")
    summary.cell(summary_total_row, 5, f"=SUM(E2:E{summary_total_row - 1})")
    summary.cell(
        summary_total_row,
        6,
        f"=IF(SUM(D2:E{summary_total_row - 1})=0,0,"
        f"SUM(D2:D{summary_total_row - 1})/SUM(D2:E{summary_total_row - 1}))",
    )
    summary.cell(summary_total_row, 1).font = header_font
    summary.cell(summary_total_row, 3).font = header_font
    summary.cell(summary_total_row, 4).font = header_font
    summary.cell(summary_total_row, 5).font = header_font
    summary.cell(summary_total_row, 6).font = header_font
    summary.cell(summary_total_row, 3).number_format = CURRENCY_FORMAT
    summary.cell(summary_total_row, 4).number_format = "0"
    summary.cell(summary_total_row, 5).number_format = "0"
    summary.cell(summary_total_row, 6).number_format = "0.00%"
    autosize_columns(summary)
    summary.column_dimensions["D"].width = 20
    summary.column_dimensions["E"].width = 17
    summary.column_dimensions["F"].width = 17

    default_sheet = workbook["Sheet"] if "Sheet" in workbook.sheetnames else None
    if default_sheet is not None and not any(
        cell.value is not None for row in default_sheet.iter_rows() for cell in row
    ):
        workbook.remove(default_sheet)

    active_account_names = {
        worksheet.title.casefold()
        for worksheet, status in accounts
        if status == "Active"
    }
    account_worksheets = [
        worksheet
        for worksheet in workbook.worksheets
        if worksheet is not summary
        and worksheet.title != "Sheet"
        and worksheet.title not in daily_breakdown_titles
        and not worksheet.title.endswith(DAILY_BREAKDOWN_SUFFIX)
    ]
    account_worksheets.sort(
        key=lambda worksheet: (
            worksheet.title.casefold() not in active_account_names,
            worksheet.title.casefold(),
        )
    )
    other_worksheets = [
        worksheet
        for worksheet in workbook.worksheets
        if worksheet is not summary
        and worksheet not in account_worksheets
        and worksheet.title not in daily_breakdown_titles
    ]
    ordered_account_sheets = []
    for worksheet in account_worksheets:
        ordered_account_sheets.append(worksheet)
        if worksheet.title in daily_breakdowns:
            ordered_account_sheets.append(daily_breakdowns[worksheet.title])
    workbook._sheets = [
        summary,
        *ordered_account_sheets,
        *other_worksheets,
    ]

    CONVERTED_DIR.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    print(f"Updated {output_path.relative_to(ROOT)}")


if __name__ == "__main__":
    main()