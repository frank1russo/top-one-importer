# top-one-importer
Reads one or more csv files from Top One Futures and converts it to an excel file. 

Each csv is placed in its own worksheet. Trades are sorted by Open Time ascending and grouped into
trading days that start at 6:00pm Eastern the evening before and end at 5:00pm on the trading day.
Each worksheet shows commissions as negative amounts, calculates Total PnL per trade, and shows a
daily Total PnL on the final trade row of each group.

The Summary worksheet lists accounts sorted by status and account name, and reports each account's
Active or Inactive status, Total PnL, successful and failed trade counts, win percentage, and
remaining amount until funding, plus totals across accounts. An account is marked inactive when its
CSV filename contains the word "Inactive" (case-insensitive). Only accounts with a CSV in the
imports folder appear on the summary. Account worksheets are ordered with Active accounts first,
alphabetically within each group. Win percentage is winning trades divided by wins plus losses;
breakeven trades are excluded.

Each imported account also gets an `Account number Daily Breakdown` worksheet. It lists each
Monday-Friday calendar week across two rows: dates on the first row and daily Total PnL on the
second. Each date and PnL pair is outlined as one cell, with weekly PnL and the month's PnL on the
final week of each month. Positive daily PnL is shown in white on green, negative daily PnL in white
on red, and zero daily PnL is unformatted.

To download the csv files log into your accounts at toponefutures.com, click on the account tab on
the left and choose an account. Scroll to the bottom of the account page, click the Trade History 
tab, and click the Download CSV button on the right above the table. 

Copy the csv files into the project's imports folder and then run the command ./run_converter.sh
from the project's root folder.