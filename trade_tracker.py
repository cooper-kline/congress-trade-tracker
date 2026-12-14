
import csv, json, os, time
import hashlib # create IDs for trades
from datetime import datetime, timedelta
import requests # HTTP requests to Bargo API

import yfinance as yf
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, Reference

# ===========================================================================
# Setup
# ===========================================================================
trade_history = "trade_history.csv"
seen_trades = "seen_trades.json"
benchmark = "SPY"

bargo_url = "https://www.bargo.ai/free-apis/congress/v1"
API_KEY = os.getenv("BARGO_API_KEY") # Retrieves my Bargo API key from local PC. "setx BARGO_API_KEY <my_key>" in the terminal.
watchlist = "watchlist.json"
defaultList = ["Nancy Pelosi", "Daniel Meuser"]
watch_list = []
checkEvery = 6*60 # how often the loop runs (when on); Currently set to 6 hours so the 100-request/day limit is not reached by Bargo API (not being used currenlty)

session = requests.Session()
if API_KEY:
    session.headers["X-Api-Key"] = API_KEY # needed for Bargo API to work properly

def make_trade(name, trade_type, ticker, amount_range, transaction_date, reported_date):
    key = f"{name} {trade_type} {ticker} {amount_range} {transaction_date}"
    trade_id = hashlib.sha1(key.encode()).hexdigest()[:12] # creates trade ID
    return {
        "trade_id": trade_id,
        "name": name,
        "trade_type": trade_type,
        "ticker": ticker,
        "amount_range": amount_range,
        "transaction_date": transaction_date,
        "reported_date": reported_date,
    }
# ===========================================================================
# watch_list setup
# ===========================================================================
def fetch_live():
    if not API_KEY: # makes sure API key is set up on computer
        print("No Bargo API key found (run 'setx BARGO_API_KEY <key>' in terminal).")
        return False
    while True:
        choice = input("[F]etch new live trades, or [R]ebuild the report from trade_history.csv? ").strip().lower()
        if choice in ("f", "fetch"):
            print("\nMode: FETCH")
            return True
        elif choice in ("r", "rebuild"):
            print("\nMode: REBUILD")
            return False
        else:
            print("  Please type F or R.")

def load_watchlist(): # lets user edit current watchlist
    if os.path.exists(watchlist):
        with open(watchlist, "r") as f:
            return json.load(f)
    return list(defaultList)

def save_watchlist(): # save watchlist
    with open(watchlist, "w") as f:
        json.dump(watch_list, f, indent=2)

def show_watchlist(): # shows current watchlist
    print("\nCurrent watchlist:")
    if len(watch_list)==0:
        print("(empty)")
    for i, name in enumerate(watch_list, start=1):
        print(f"{i}. {name}")

def edit_watchlist():
    while True:
        show_watchlist()
        choice = input("\n[A]dd a name, [R]emove a name, or press Enter to continue: ").strip().lower()
        if choice == "": # continue
            break
        elif choice == "a": # add
            name = input('Name: ').strip()
            if not name: # no name entered
                print("  No name entered.")
            else:
                alreadyListed = False
                for n in watch_list:
                    if name.lower() == n.lower(): # checks capitalizations
                        alreadyListed = True
                if alreadyListed: # name already listed
                    print(f"{name} is already on the watchlist.")
                else: # valid new name
                    watch_list.append(name)
                    print(f"Added {name}.")
        elif choice == "r": # remove
            entry = input("Number or name to remove: ").strip()
            if entry.isdigit() and 1 <= int(entry) <= len(watch_list): # if they typed a number
                removed = watch_list.pop(int(entry) - 1) # remove
                print(f"Removed {removed}.")
            else:
                match = None
                for n in watch_list:
                    if n.lower() == entry.lower(): # checks capitzlations
                        match = n # remember the name exactly as it is written on the list
                if match != None:
                    watch_list.remove(match)
                    print(f"Removed {match}.")
                else: # not on the list
                    print(f"'{entry}' is not on the watchlist.")
        else: # anything other than a, r, or Enter
            print("  Please type A, R, or just press Enter.")
    save_watchlist()
# ===========================================================================
# Collect new trades
# ===========================================================================
def collect_trades():

    try: # If the internet or Bargo API is not working
        raw = []
        print("Fetching trades from Bargo...")

        for person in watch_list:
            print(f"Requesting trades for {person}...")
            response = session.get(f"{bargo_url}/trades", params={"member": person, "limit": 250}, timeout=30) 
            response.raise_for_status()
            raw.extend(response.json().get("trades", []))
        return raw
    except (requests.RequestException, ValueError) as e: # any network or HTTP error from the requests library
        print(f"Bargo request failed ({e}) - no new trades were saved this run.")
        return None

# ===========================================================================
# normalize: Turn trade data into a consistent format
# ===========================================================================
def normalize(raw):
    return make_trade(
        name=(raw.get("member") or raw.get("name", "")).strip(),
        trade_type=raw.get("type", "").strip().title(), # "purchase" -> "Purchase"
        ticker=raw.get("ticker", "").strip().upper(), # "nvda" -> "NVDA"
        amount_range=(raw.get("amount_range") or raw.get("amount", "")).strip(),
        transaction_date=raw.get("transaction_date", "")[:10],
        reported_date=(raw.get("disclosure_date") or raw.get("reported_date", ""))[:10])

# ===========================================================================
# Filter for only the people on the watchlist
# ===========================================================================
def isPerson(trade_name, person):
    return person.lower() in trade_name.lower() # lowercase both so capitalization doesn't matter

def filterTracked(trades):
    kept = []
    for t in trades:
        for person in watch_list:
            if isPerson(t["name"], person):
                kept.append(t)
                break
    return kept
# ===========================================================================
# Check ID's and remove the duplicates
# ===========================================================================
def load_seen():
    if not os.path.exists(seen_trades):
        return set()
    with open(seen_trades, "r") as f:
        return set(json.load(f))
    
def save_SeenIDs(seen):
    with open(seen_trades, "w") as f:
        json.dump(sorted(seen),f)

def findNew(trades, seen):
    new = []
    for t in trades:
        if t["trade_id"] not in seen:
            new.append(t)
    return new
# ===========================================================================
# Save trades for future use
# ===========================================================================

def save_trades(trades):
    file_exists = os.path.exists(trade_history)
    with open(trade_history, "a", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["trade_id","name","trade_type","ticker","amount_range","transaction_date","reported_date"])
        if not file_exists:
            writer.writeheader()
        for t in trades:
            writer.writerow(t)

def load_history(): # reads every trade ever saved so reports aren't limited to the API's 3-month (free version) window
    if not os.path.exists(trade_history):
        return []
    trades = []
    ids = set()
    with open(trade_history, "r", newline="") as f:
        for row in csv.DictReader(f):
            trade = make_trade(row["name"], row["trade_type"], row["ticker"], row["amount_range"], row["transaction_date"], row["reported_date"])
            if trade["trade_id"] in ids: # older runs saved some trades more than once
                continue
            ids.add(trade["trade_id"])
            trades.append(trade)
    return trades

def check_for_new():

    raw = collect_trades()

    if raw == None: # the Bargo request failed
        return []

    trades = [normalize(r) for r in raw]
    print(f"Formatting {len(raw)} trades...")

    tracked = filterTracked(trades)
    print(f"Filtering for watchlist names... {len(tracked)} kept")

    seen = load_seen()
    for t in load_history(): # trades saved before seen_trades.json was being written
        seen.add(t["trade_id"])
    
    new = findNew(tracked, seen)
    print(f"Checking for duplicates... {len(new)} new")

    if new:
        print(f"Saving {len(new)} new trades to {trade_history}...")
        save_trades(new)
        for t in new:
            seen.add(t["trade_id"])
        save_SeenIDs(seen)

    return new
    
# ===========================================================================
# Check prices $$$
# ===========================================================================
PriceCache = {}

def check_price(ticker, date="latest"):
    if ticker == "":
        return None

    yahoo_symbol = ticker.replace(".", "-") # Yahoo writes BRK.B as BRK-B so we need to convert live data that uses a period into a dash
    if yahoo_symbol not in PriceCache:
        hist = yf.Ticker(yahoo_symbol).history(period="max")
        PriceCache[yahoo_symbol] = hist.dropna(subset=["Close"]) # Yahoo sometimes adds a row for today with no close yet

    hist = PriceCache[yahoo_symbol]
    if hist.empty:
        return None

    if date == "latest":
        return float(hist["Close"].iloc[-1])
    before = hist.loc[:date, "Close"]
    return float(before.iloc[-1]) if not before.empty else None

def rangeMid(amount_range): # turns "$1,001 - $15,000" into 8000.5
    numbers = []
    for part in amount_range.split("-"):
        cleaned = part.replace("$", "").replace(",", "").replace("Over", "").strip()
        try:
            numbers.append(float(cleaned))
        except ValueError:
            return 0 # prevents crashes
    return sum(numbers) / len(numbers)

# ===========================================================================
# Estimate holdings for each person
# ===========================================================================

def trans_date(trade):
    return trade["transaction_date"]

def EstimateHoldings(trades):

    shares = {}

    for trade in sorted(trades, key=trans_date):
        price = check_price(trade["ticker"], trade["transaction_date"])
        if not price:
            continue

        est_shares = rangeMid(trade["amount_range"]) / price

        if trade["trade_type"] == "Purchase":
            shares[trade["ticker"]] = shares.get(trade["ticker"], 0) + est_shares
        elif trade["trade_type"].startswith("Sale"):
            if "Full" in trade["trade_type"]:
                shares[trade["ticker"]] = 0
            else:
                shares[trade["ticker"]] = max(0, shares.get(trade["ticker"], 0) - est_shares)

    stillHeld = {}

    for ticker in shares:
        if shares[ticker] > 0:
            stillHeld[ticker] = shares[ticker]
    return stillHeld

# ===========================================================================
# Portfolio holdings (not currently used)
# ===========================================================================
def portfolio_report(holdings):

    values = {}
    total = 0

    for tik in holdings:
        price = check_price(tik)
        if price == None:
            price = 0

        values[tik] = holdings[tik] * price
        total = total + values[tik]
    print("  {:<8}{:>16}{:>12}".format('Ticker', 'Est. Value', 'Allocation'))
    
    for tik in sorted(values, key=values.get, reverse=True):
        val = values[tik]
        if total > 0:
            pct = 100 * val / total
        else:
            pct = 0
        print("  {:<8}{:>16,.0f}{:>11.1f}%".format(tik,val,pct))
    print("  {:<8}{:>16,.0f}".format('TOTAL', total))
# ===========================================================================
# Compare holdings to S&P 500 (not currently used)
# ===========================================================================
def benchmark_report(trades):

    print("  {:<8}{:<12}{:>9}{:>9}{:>7}".format('Ticker', 'Bought', 'Stock', 'S&P 500', 'Beat?'))
    for trade in trades:
        if trade["trade_type"] != "Purchase":
            continue

        stock_then = check_price(trade["ticker"], trade["transaction_date"])
        stock_now = check_price(trade["ticker"])
        spy_then = check_price(benchmark, trade["transaction_date"]) 
        spy_now = check_price(benchmark)
    
        if stock_then == None or stock_now == None or spy_then == None or spy_now == None:
            continue
        stock_return = (stock_now / stock_then - 1) * 100
        spy_return = (spy_now / spy_then - 1) * 100
        if stock_return > spy_return:
            beat = "Yes"
        else:
            beat = "No"
        print("  {:<8}{:<12}{:>8.1f}%{:>8.1f}%{:>7}".format(trade['ticker'], trade['transaction_date'], stock_return, spy_return, beat))

# ===========================================================================
# Excel report
# ===========================================================================
headerColor = "1F3864" # dark blue for table headers
def xl_name():
    return "portfolio_report.xlsx" # ends up next to the script

def put(ws, row, col, value, bold=False, fmt=None, color="000000", fill=None, size=10): # every cell goes through here so the styling stays the same
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name="Arial", size=size, bold=bold, color=color)
    if fmt:
        cell.number_format = fmt # EX: "$#,##0" or "0.0%"
    if fill:
        cell.fill = PatternFill("solid", start_color=fill)
    return cell # so callers can tack on things like alignment

def header_row(ws, row, col, labels):
    for i, label in enumerate(labels):
        put(ws, row, col + i, label, bold=True, color="FFFFFF", fill=headerColor)
        ws.cell(row=row, column=col + i).alignment = Alignment(horizontal="center", wrap_text=True) # wrap so long headers don't need super wide columns

def portfolio_on(trades, day): # replays one person's trades up to a day, returns (invested, value, S&P value) or None
    shares = {}
    spyShares = {} # pretend S&P position for each stock, so each buy/sell gets mirrored with the same dollars on the same day
    cash = 0.0
    SPYcash = 0.0
    invested = 0.0
    
    for trade in sorted(trades, key=trans_date):
        if trade["transaction_date"] > day:
            break
        price = check_price(trade["ticker"], trade["transaction_date"])
        spy_price = check_price(benchmark, trade["transaction_date"])
        dollars = rangeMid(trade["amount_range"]) # Midpoint is an estimate
        if not price or not spy_price or not dollars:
            continue
        if trade["trade_type"] == "Purchase":
            shares[trade["ticker"]] = shares.get(trade["ticker"], 0) + dollars / price
            spyShares[trade["ticker"]] = spyShares.get(trade["ticker"], 0) + dollars / spy_price
            invested += dollars
        elif trade["trade_type"].startswith("Sale") and shares.get(trade["ticker"], 0) > 0:
            held = shares[trade["ticker"]]
            if "Full" in trade["trade_type"]:
                sold = held
            else:
                sold = min(dollars / price, held) # midpoint guess can be bigger than what we think they own
            fraction = sold / held
            cash += sold * price
            spy_sold = spyShares[trade["ticker"]] * fraction # sell the same fraction of the S&P side so the comparison stays fair
            SPYcash += spy_sold * spy_price
            shares[trade["ticker"]] -= sold
            spyShares[trade["ticker"]] -= spy_sold
        # sales of stock bought before the data starts get skipped, there's no buy price to compare against
    if invested == 0:
        return None
    spy_today = check_price(benchmark, day)
    if spy_today == None:
        return None
    value = cash # sale money still counts toward what they have
    
    for tk in shares:
        if shares[tk] > 0:
            price_today = check_price(tk, day)
            if price_today == None:
                return None # skip the day, otherwise the chart shows a fake drop
            value = value + shares[tk] * price_today
    total_spy_shares = 0
    
    for tk in spyShares:
        total_spy_shares = total_spy_shares + spyShares[tk]
    spy_value = SPYcash + total_spy_shares * spy_today
    return invested, value, spy_value

def chart_dates(start): # weekly points are enough for a year long chart and way faster than daily
    today = datetime.now()
    day = datetime.strptime(start, "%Y-%m-%d")
    dates = []
    while day < today:
        dates.append(day.strftime("%Y-%m-%d"))
        day += timedelta(days=7)
    dates.append(today.strftime("%Y-%m-%d")) # always end on today even if it's not a full week
    return dates

def write_recent(ws, row, tracked, kind): # kind: "Purchase" or "Sale"
    row += 1
    if kind == "Purchase":
        title = "Most Recent Purchases (all purchases on that date)"
    else:
        title = "Most Recent Sales (all sales on that date)"
    put(ws, row, 1, title, bold=True, size=12)
    row += 1
    header_row(ws, row, 1, ["Person", "Transacted", "Reported", "Type", "Ticker", "Amount Range", "% Since Trade"]) # A-G
    row += 1
    found_any = False
    for person in watch_list:
        theirTrades = []
        for t in tracked:
            if isPerson(t["name"], person) and t["trade_type"].startswith(kind): # startswith so "Sale (Full)" and "Sale (Partial)" both work
                theirTrades.append(t)
        if not theirTrades:
            continue
        latest = max(t["transaction_date"] for t in theirTrades) # YYYY-MM-DD strings sort the same as dates
        for t in theirTrades:
            if t["transaction_date"] == latest: # they usually file a bunch of trades on the same day so show all of them
                put(ws, row, 1, t["name"])
                put(ws, row, 2, t["transaction_date"])
                put(ws, row, 3, t["reported_date"])
                put(ws, row, 4, t["trade_type"])
                put(ws, row, 5, t["ticker"])
                put(ws, row, 6, t["amount_range"])
                then = check_price(t["ticker"], t["transaction_date"])
                now = check_price(t["ticker"])
                if then and now:
                    put(ws, row, 7, now / then - 1, fmt="0.0%", color="0000FF")
                else:
                    put(ws, row, 7, "N/A").alignment = Alignment(horizontal="right") # delisted or bad ticker
                row += 1
                found_any = True
    if not found_any:
        put(ws, row, 1, f"No {kind.lower()}s in history.", color="595959")
        row += 1
    return row

def write_person_chart(ws, name, dates, mine, spy, col, count): # Excel numbers for charts (placed it far right)
    middle = len(dates) // 2
    put(ws, 3, col, name, bold=True)
    header_row(ws, 4, col, ["Date", "Axis Label", name, "S&P 500 (Same $)"])
    for i in range(len(dates)):
        put(ws, 5 + i, col, dates[i])
        if i == 0 or i == middle or i == len(dates) - 1: # 53 date labels is unreadable and unnecessary so only show beginning, middle, and end
            put(ws, 5 + i, col + 1, dates[i])
        else:
            put(ws, 5 + i, col + 1, "")
        if mine[i] != None: # left blank before their first purchase so the line starts there instead of at 0%
            put(ws, 5 + i, col + 2, mine[i], fmt="0.0%", color="0000FF")
            put(ws, 5 + i, col + 3, spy[i], fmt="0.0%", color="0000FF")
    last_row = 4 + len(dates)

    chart = LineChart()
    chart.title = f"{name} vs. S&P 500"
    chart.y_axis.title = "Gain/loss"
    chart.y_axis.number_format = "0%"
    chart.x_axis.title = "Date"
    chart.add_data(Reference(ws, min_col=col + 2, max_col=col + 3, min_row=4, max_row=last_row), titles_from_data=True) # starts at the header row so those become the legend names
    chart.set_categories(Reference(ws, min_col=col + 1, min_row=5, max_row=last_row))
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1
    chart.height = 8.5 # cm
    chart.width = 16
    chart.roundedCorners = False
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.title.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    trader = chart.series[0]
    trader.smooth = False 
    trader.graphicalProperties.line.dashStyle = "solid"
    trader.graphicalProperties.line.solidFill = headerColor
    trader.graphicalProperties.line.width = 25400
    spy_line = chart.series[1]
    spy_line.smooth = False
    spy_line.graphicalProperties.line.dashStyle = "solid"
    spy_line.graphicalProperties.line.solidFill = "8B0000" # dark red
    spy_line.graphicalProperties.line.width = 31750 # makes line little thicker

    if count % 2 == 0: # two charts per row, left one at H and right one at R
        anchor_col = "H"
    else:
        anchor_col = "R"
    anchor_row = 4 + (count // 2) * 18 # one chart is about ~~18 rows tall
    ws.add_chart(chart, f"{anchor_col}{anchor_row}")

def export_excel(tracked, new_trades):
    print("Building Excel report...")
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    put(ws, 1, 1, "Congressional Trade Tracker - Summary", bold=True, size=14)
    put(ws, 2, 1, f"Generated {datetime.now():%Y-%m-%d %H:%M} | Data: Bargo Congress Trades API (https://www.bargo.ai)", color="595959")

    # summary table (A-F)
    header_row(ws, 4, 1, ["Person", "Est. Invested", "Est. Current Value", "Net Gain/Loss", "S&P 500 (Same $)", "Difference"])
    row = 5
    data_col = 30 # chart data starts at AD so it's outside the print area
    chart_count = 0 # decides where the next chart goes
    one_year_ago = (datetime.now() - timedelta(days=365)).strftime("%Y-%m-%d") # charts only show the last year, the table still uses all the history
    today = datetime.now().strftime("%Y-%m-%d")
    for person in watch_list:
        theirTrades = []
        for t in tracked:
            if isPerson(t["name"], person):
                theirTrades.append(t)
        if not theirTrades:
            put(ws, row, 1, person) # still list them so it's clear they were checked
            put(ws, row, 2, "No trades in history", color="595959")
            row += 1
            continue
        full_name = theirTrades[0]["name"] # use the name the way it's written in the disclosures, not how it was typed into the watchlist
        print(f"Calculating {full_name}'s portfolio...")
        put(ws, row, 1, full_name, bold=True)

        now = portfolio_on(theirTrades, today)
        holdings = EstimateHoldings(theirTrades)
        holdings_value = 0 # this is just what's still held, D also counts money from sales
        for tk in holdings:
            price = check_price(tk)
            if price != None:
                holdings_value = holdings_value + holdings[tk] * price
        if now == None: # nothing they bought could be priced
            put(ws, row, 2, "N/A").alignment = Alignment(horizontal="right")
            put(ws, row, 3, holdings_value, fmt="$#,##0", color="0000FF")
            put(ws, row, 4, "N/A").alignment = Alignment(horizontal="right")
            put(ws, row, 5, "N/A").alignment = Alignment(horizontal="right")
        else:
            invested, value, spy_value = now
            put(ws, row, 2, invested, fmt="$#,##0", color="0000FF")
            put(ws, row, 3, holdings_value, fmt="$#,##0", color="0000FF")
            put(ws, row, 4, value / invested - 1, fmt="0.0%", color="0000FF")
            put(ws, row, 5, spy_value / invested - 1, fmt="0.0%", color="0000FF")
        put(ws, row, 6, f'=IF(AND(ISNUMBER(D{row}),ISNUMBER(E{row})),D{row}-E{row},"N/A")', fmt="0.0%").alignment = Alignment(horizontal="right") # a formula so it updates if D or E get edited by hand, positive = beat the S&P

        dates = chart_dates(one_year_ago)
        print(f"Building {full_name}'s chart...")
        mine = []
        spy = []
        for d in dates:
            point = portfolio_on(theirTrades, d)
            if point != None:
                mine.append(point[1] / point[0] - 1)
                spy.append(point[2] / point[0] - 1)
            else:
                mine.append(None) # both blank so the two lines start on the same week
                spy.append(None)
        if mine.count(None) < len(mine): # no chart if there's nothing to draw
            print(f"Writing {full_name}'s chart...")
            write_person_chart(ws, full_name, dates, mine, spy, data_col, chart_count)
            data_col += 5 # 4 columns of data + 1 blank between people
            chart_count += 1
        row += 1

    # new trades from this run
    print("Writing new trades and recent activity...")
    row += 2
    put(ws, row, 1, "New Trades This Run", bold=True, size=12)
    row += 1
    header_row(ws, row, 1, ["Person", "Transacted", "Reported", "Type", "Ticker", "Amount Range"])
    row += 1
    if not new_trades: # always empty on a rebuild run
        put(ws, row, 1, "No new trades this run.", color="595959")
        row += 1
    for t in sorted(new_trades, key=trans_date, reverse=True): # newest first
        put(ws, row, 1, t["name"])
        put(ws, row, 2, t["transaction_date"])
        put(ws, row, 3, t["reported_date"])
        put(ws, row, 4, t["trade_type"])
        put(ws, row, 5, t["ticker"])
        put(ws, row, 6, t["amount_range"])
        row += 1

    row = write_recent(ws, row, tracked, "Purchase")
    row = write_recent(ws, row, tracked, "Sale")
    row += 1

    widths = {"A": 24, "B": 14, "C": 17, "D": 14, "E": 17, "F": 20, "G": 14}
    for col in widths:
        ws.column_dimensions[col].width = widths[col]

    chart_rows = 4 + ((chart_count + 1) // 2) * 18 # the charts can go further down than the tables
    ws.print_area = f"A1:AB{max(row, chart_rows)}" # stops before AD so the chart data doesn't print
    ws.page_setup.orientation = "landscape" # so the charts fit next to the table
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True # the two lines above don't do anything without this

    path = xl_name()
    try:
        wb.save(path)
    except PermissionError: # Windows locks the file if it's still open in Excel
        print(f"Could not save {path} - close it in Excel and run again.")
        return
    print(f"\nExcel report saved: {os.path.abspath(path)}")
    if hasattr(os, "startfile"):
        os.startfile(path)

# ===========================================================================
# Main!
# ===========================================================================

def main(loop=False): # loop=True keeps the tracker running (for raspberry pi if used)
    live = fetch_live()
    watch_list[:] = load_watchlist()
    edit_watchlist()

    if len(watch_list)==0:
        print("\nWatchlist is empty")
        return
    
    new_trades = []
    if live == True:
        new_trades = check_for_new()

    print("Loading trade history...")
    history = filterTracked(load_history())
    export_excel(history, new_trades)

    while loop and live:
        time.sleep(checkEvery*60)
        check_for_new()

if __name__ == "__main__":
    main(loop=False) # change to True if program is always on (raspberry pi?)
