# top-one-importer
Reads one or more csv files from Top One Futures and converts it to an excel file. 

Each csv is placed in its own worksheet. Trades are grouped into trading days that start at
6:00pm Eastern the evening before and end at 5:00pm on the trading day. Each worksheet calculates
Total PnL per trade and a daily Total PnL on the final trade row of each group.

The final excel file contains a summary worksheet that includes a sum of all accounts.

To download the csv files log into your accounts at toponefutures.com, click on the account tab on
the left and choose an account. Scroll to the bottom of the account page, click the Trade History 
tab, and click the Download CSV button on the right above the table. 

Copy the csv files into the project's imports folder and then run the command ./run_converter.sh
from the project's root folder.