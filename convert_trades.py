import csv
import re
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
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
    for csv_path in csv_files:
        worksheet, _, new_count = update_trade_worksheet(workbook, csv_path)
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
        if worksheet is not summary and worksheet.title != "Sheet"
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
        if worksheet is not summary and worksheet not in account_worksheets
    ]
    workbook._sheets = [summary, *account_worksheets, *other_worksheets]

    CONVERTED_DIR.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    print(f"Updated {output_path.relative_to(ROOT)}")


if __name__ == "__main__":
    main()