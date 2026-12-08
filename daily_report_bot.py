"""
daily_report_bot.py
Gen AI Architect Program - Assignment 1: PyAutoGUI Automation

WHAT THIS BOT DOES (on its own, like a person at the keyboard):
  1. Opens Chrome on NSE's "New 52 Week High" page.
  2. Waits until the page has REALLY loaded (it keeps copying the page text
     until the stock table is in it - it never works with an empty page).
  3. Loads the full list of stocks at a 52-week high and picks the
     TOP 20 by % change for the day.
  4. Opens Microsoft Excel with a blank workbook.
  5. Adds one row per stock: date & time (generated now), the stock data,
     and a short comment.
  6. Saves the file as  output/daily_report_YYYY-MM-DD.xlsx
  7. Takes a screenshot of the final sheet -> output/daily_report_YYYY-MM-DD.png

Platform: Windows + Google Chrome + Microsoft Excel (desktop).

SAFETY: while the bot runs, do NOT touch the mouse or keyboard.
        To stop it in an emergency, slam the mouse into the TOP-LEFT corner
        of the screen (PyAutoGUI fail-safe).
"""

import json
import os
import re
import sys
import time
from datetime import datetime

import pyautogui        # core: controls mouse, keyboard, screenshots
import pyperclip        # helper: reads/writes the clipboard (what Ctrl+C copied)
import pygetwindow as gw  # helper: finds, focuses and maximises windows by title


# ---------------------------------------------------------------------------
# SETTINGS - change these if you need to
# ---------------------------------------------------------------------------

# The page a person would open to see today's 52-week highs.
NSE_PAGE_URL = "https://www.nseindia.com/market-data/52-week-high-equity-market"

# The same data, as the full list (the page only shows 50 rows at a time).
# It only works AFTER the page above has been opened in the same browser,
# because NSE first sets its cookies on that page.
NSE_DATA_URL = "https://www.nseindia.com/api/live-analysis-data-52weekhighstock"

TOP_N = 20                      # how many stocks go into the report

# Time limits (seconds). If something takes longer than this, the bot stops
# with a clear message instead of carrying on with wrong/empty data.
WINDOW_TIMEOUT = 30             # max wait for a window (Chrome/Excel/Run/Save As) to appear
PAGE_LOAD_TIMEOUT = 60          # max wait for NSE data to appear on screen
SAVE_TIMEOUT = 30               # max wait for the .xlsx file to appear on disk
RETRY_INTERVAL = 2              # pause between two "is it ready yet?" checks

# Small pauses so the apps can keep up with the bot.
pyautogui.PAUSE = 0.3           # automatic pause after EVERY pyautogui action
pyautogui.FAILSAFE = True       # mouse in top-left corner = emergency stop
TYPE_INTERVAL = 0.03            # delay between typed characters

# Output files go into an "output" folder next to this script.
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "output")

# Column headings for the Excel sheet.
HEADERS = ["Date & Time", "Rank", "Symbol", "Company", "LTP (Rs)",
           "% Change", "New 52W High", "Prev 52W High", "Comment"]


# ---------------------------------------------------------------------------
# SMALL HELPERS
# ---------------------------------------------------------------------------

def log(message):
    """Print a timestamped progress message so you can follow the bot."""
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {message}")


def stop(message):
    """Stop the bot with a clear reason (instead of a confusing crash)."""
    log(f"STOPPED: {message}")
    sys.exit(1)


def title_matches(title, title_part, also="", exact=False):
    """True if a window title is the one we are looking for."""
    title = (title or "").strip()
    if not title:
        return False
    if exact:
        return title == title_part
    return title_part.lower() in title.lower() and also.lower() in title.lower()


def wait_for_window(title_part, timeout=WINDOW_TIMEOUT, exact=False, also=""):
    """
    WAIT HANDLING: apps take a few seconds to open, so instead of one fixed
    sleep we check every second whether the window exists yet.
    - exact=False: the title only has to CONTAIN `title_part` (and `also`)
    - exact=True : the title must be exactly `title_part` (e.g. the "Run" box)
    Returns the window, or stops the bot after `timeout` seconds.
    """
    log(f"Waiting for window '{title_part}' (up to {timeout}s)...")
    end_time = time.time() + timeout
    while time.time() < end_time:
        for w in gw.getWindowsWithTitle(title_part):
            title = w.title.strip()
            if title_matches(title, title_part, also, exact):
                log(f"Found window: {title}")
                return w
        time.sleep(1)
    stop(f"window '{title_part}' did not appear within {timeout} seconds.")


def focus_window(window, title_part, maximise=True, also=""):
    """
    RIGHT-WINDOW HANDLING: bring `window` to the front and CHECK that it really
    is the active window before typing anything. Typing into the wrong window
    is the most common PyAutoGUI mistake, so we verify and retry.
    """
    for attempt in range(1, 4):
        try:
            if window.isMinimized:
                window.restore()
            window.activate()
        except Exception:
            # Windows sometimes refuses activate(). Minimise + restore is a
            # safe fallback that brings the window forward without clicking
            # anything inside it.
            try:
                window.minimize()
                time.sleep(0.5)
                window.restore()
            except Exception:
                pass
        time.sleep(1)                                  # let Windows finish switching

        active = gw.getActiveWindow()
        if active is not None and title_matches(active.title, title_part, also):
            if maximise and not window.isMaximized:
                window.maximize()
                time.sleep(1)                          # let the window finish resizing
            log(f"Focused: {active.title}")
            return
        log(f"Focus attempt {attempt} failed, retrying...")
    stop(f"could not bring '{title_part}' to the front.")


def open_with_run_dialog(command):
    """
    Open a program the way a person can: Win+R, type the command, Enter.
    We WAIT for the Run box to appear before typing into it.
    """
    pyautogui.hotkey("win", "r")
    run_box = wait_for_window("Run", timeout=10, exact=True)
    focus_window(run_box, "Run", maximise=False)
    pyautogui.write(command, interval=TYPE_INTERVAL)
    pyautogui.press("enter")


def copy_screen_text():
    """
    Select everything on the page (Ctrl+A), copy it (Ctrl+C), return the text.
    The clipboard is emptied first, so an old copy can never be mistaken
    for fresh data.
    """
    pyperclip.copy("")
    pyautogui.hotkey("ctrl", "a")
    pyautogui.hotkey("ctrl", "c")
    time.sleep(0.5)                                    # give the clipboard a moment
    return pyperclip.paste() or ""


def give_page_focus(window):
    """
    Make sure keystrokes go to the web PAGE, not the address bar.
    We click the page's scrollbar (right edge, middle): it never opens a link,
    it just scrolls a little - harmless, because Ctrl+A selects the whole page.
    """
    screen_w, _ = pyautogui.size()
    right_edge = min(window.left + window.width, screen_w)
    pyautogui.click(right_edge - 12, window.top + window.height // 2)
    time.sleep(0.5)


# ---------------------------------------------------------------------------
# READING THE NSE DATA (pure Python - no mouse/keyboard here)
# ---------------------------------------------------------------------------

# One table row as it appears in the copied page text, e.g.
# 360ONE  EQ  1,249.00  1.71  1,255.00  1,250.00  30-Nov-2026
ROW_PATTERN = re.compile(
    r"([A-Z0-9][A-Z0-9&\-]*)\s+"           # symbol
    r"([A-Z0-9]{2})\s+"                    # series (EQ, BE, SM ...)
    r"([\d,]+\.\d+)\s+"                    # LTP
    r"(-?[\d,]+\.\d+)\s+"                  # % change
    r"([\d,]+\.\d+)\s+"                    # new 52-week high
    r"([\d,]+\.\d+)\s+"                    # previous 52-week high
    r"(\d{2}-[A-Za-z]{3}-\d{4})"           # previous high date
)


def to_number(text):
    """'1,249.00' -> 1249.0"""
    return float(str(text).replace(",", ""))


def parse_page_rows(page_text):
    """
    Read stock rows from the copied text of the 52-week-high PAGE.
    Used (a) to confirm the page has loaded, and (b) as a backup data source.
    """
    if "SYMBOL" not in page_text.upper():
        return []                                      # table header not there yet
    table_text = page_text[page_text.upper().index("SYMBOL"):]
    stocks = []
    for m in ROW_PATTERN.finditer(table_text):
        stocks.append({
            "symbol": m.group(1),
            "company": "",                             # not shown in the page table
            "ltp": to_number(m.group(3)),
            "pchange": to_number(m.group(4)),
            "new_high": to_number(m.group(5)),
            "prev_high": to_number(m.group(6)),
        })
    return stocks


def parse_data_json(copied_text):
    """
    Read the FULL list from the copied data page.
    Returns (stocks, as_on_time). Returns ([], None) if the text is not
    complete yet - so the caller simply tries again.
    """
    start, end = copied_text.find("{"), copied_text.rfind("}")
    if start == -1 or end <= start:
        return [], None
    try:
        data = json.loads(copied_text[start:end + 1])  # Chrome may add "Pretty-print" text around it
    except json.JSONDecodeError:
        return [], None

    stocks = []
    for item in data.get("data", []):
        try:
            stocks.append({
                "symbol": item["symbol"],
                "company": item.get("comapnyName", ""),  # (NSE's own spelling)
                "ltp": float(item["ltp"]),
                "pchange": float(item["pChange"]),
                "new_high": float(item["new52WHL"]),
                "prev_high": float(item["prev52WHL"]),
            })
        except (KeyError, TypeError, ValueError):
            continue                                   # skip an incomplete row
    return stocks, data.get("timestamp")


def pick_top(stocks, n=TOP_N):
    """Top n stocks by % change today (biggest gainers first)."""
    return sorted(stocks, key=lambda s: s["pchange"], reverse=True)[:n]


def make_comment(stock):
    """A short, human-style comment for each stock."""
    p = stock["pchange"]
    if p >= 10:
        return "Very strong breakout - check for news"
    if p >= 5:
        return "Strong breakout - watch closely"
    if p >= 2:
        return "Healthy momentum at new high"
    if p >= 0:
        return "Mild gain at new high"
    return "Touched 52W high but closed lower - caution"


def build_sheet_text(top_stocks, run_time):
    """
    Build the rows as tab-separated text. Pasting this into Excel puts each
    value in its own cell (tab = next column, new line = next row).
    """
    stamp = run_time.strftime("%Y-%m-%d %H:%M:%S")   # generated at run time, not typed
    lines = ["\t".join(HEADERS)]
    for rank, s in enumerate(top_stocks, start=1):
        lines.append("\t".join([
            stamp,
            str(rank),
            s["symbol"],
            s["company"],
            f"{s['ltp']:.2f}",
            f"{s['pchange']:.2f}",
            f"{s['new_high']:.2f}",
            f"{s['prev_high']:.2f}",
            make_comment(s),
        ]))
    return "\r\n".join(lines)


# ---------------------------------------------------------------------------
# THE BOT STEPS (mouse + keyboard)
# ---------------------------------------------------------------------------

def get_stock_data_from_chrome():
    """Steps 1-3: open NSE in Chrome, wait for real data, return top stocks."""

    # STEP 1 - open Chrome in a NEW window directly on the NSE page.
    log("STEP 1: Opening Chrome on the NSE 52-week-high page...")
    open_with_run_dialog(f"chrome --new-window {NSE_PAGE_URL}")

    # Wait for THIS page's window (its title contains '52 Week'), not just any
    # Chrome window - you may already have other Chrome windows open.
    chrome = wait_for_window("52 Week", timeout=WINDOW_TIMEOUT)
    focus_window(chrome, "52 Week")

    # STEP 2 - LOAD HANDLING: the page appears first, the table a few seconds
    # later. Keep copying the page until the table rows are really there.
    log("STEP 2: Waiting for the stock table to load...")
    page_stocks = []
    attempt = 0
    end_time = time.time() + PAGE_LOAD_TIMEOUT
    while time.time() < end_time:
        attempt += 1
        if attempt > 1:
            give_page_focus(chrome)                    # retry: make sure the PAGE has focus, not the address bar
        page_stocks = parse_page_rows(copy_screen_text())
        if len(page_stocks) >= 5:                      # real rows found -> page is ready
            log(f"Page loaded: {len(page_stocks)} rows visible on screen.")
            break
        log("Table not loaded yet, waiting...")
        time.sleep(RETRY_INTERVAL)
    else:
        stop("the NSE table did not load. Check your internet and try again.")

    # STEP 3 - the page shows only 50 rows (alphabetical). Open the full list
    # in the SAME tab (same cookies), wait until it is complete, then copy it.
    log("STEP 3: Loading the full list of 52-week-high stocks...")
    focus_window(chrome, "52 Week")
    pyautogui.hotkey("ctrl", "l")                      # jump to the address bar
    pyautogui.write(NSE_DATA_URL, interval=TYPE_INTERVAL)
    pyautogui.press("enter")
    time.sleep(2)                                      # the title changes after navigation

    all_stocks, as_on = [], None
    attempt = 0
    end_time = time.time() + PAGE_LOAD_TIMEOUT
    while time.time() < end_time:
        attempt += 1
        if attempt > 1:
            give_page_focus(chrome)
        all_stocks, as_on = parse_data_json(copy_screen_text())
        if len(all_stocks) >= 5:
            log(f"Full list loaded: {len(all_stocks)} stocks (data as on {as_on}).")
            break
        log("Full list not loaded yet, waiting...")
        time.sleep(RETRY_INTERVAL)
    else:
        # Backup plan: use the rows we already copied from the page.
        log("Full list did not load - using the rows copied from the page instead.")
        all_stocks = page_stocks

    top = pick_top(all_stocks)
    log(f"Top {len(top)} by % change: {', '.join(s['symbol'] for s in top)}")
    return top


def write_report_in_excel(top_stocks, run_time, xlsx_path, png_path):
    """Steps 4-7: open Excel, add the rows, save with today's date, screenshot."""

    # If today's file already exists (bot run twice), remove it first so
    # Excel does not stop to ask "replace the existing file?".
    if os.path.exists(xlsx_path):
        os.remove(xlsx_path)

    # STEP 4 - open Excel. '/e' skips the start screen and opens a blank workbook.
    log("STEP 4: Opening Microsoft Excel...")
    open_with_run_dialog("excel /e")
    # A new blank workbook is titled "Book1 - Excel" (Book2... if Excel is
    # already open). Matching "Book" AND "Excel" avoids picking another open
    # Excel file - or a Chrome tab such as "Facebook".
    excel = wait_for_window("Book", timeout=WINDOW_TIMEOUT, also="Excel")
    time.sleep(3)                                      # Excel shows its window before it is ready to type
    focus_window(excel, "Book", also="Excel")

    # STEP 5 - put the rows into the sheet.
    log("STEP 5: Adding the report rows...")
    pyautogui.hotkey("ctrl", "home")                   # go to cell A1
    pyperclip.copy(build_sheet_text(top_stocks, run_time))
    pyautogui.hotkey("ctrl", "v")                      # paste all rows at once
    time.sleep(1)

    # Check the paste really landed in Excel: copy A1 back and compare.
    pyautogui.press("esc")                             # leave paste mode
    pyautogui.hotkey("ctrl", "home")
    pyperclip.copy("")
    pyautogui.hotkey("ctrl", "c")
    time.sleep(0.5)
    if HEADERS[0] not in (pyperclip.paste() or ""):
        stop("the data did not land in Excel (cell A1 is not the heading).")
    pyautogui.press("esc")
    log("Rows added and checked.")

    # Make it readable: bold heading row + auto-fit column widths.
    pyautogui.hotkey("shift", "space")                 # select row 1
    pyautogui.hotkey("ctrl", "b")                      # bold
    pyautogui.hotkey("ctrl", "a")                      # select the data
    pyautogui.press("alt")                             # ribbon shortcut: Home > Format > AutoFit Column Width
    pyautogui.press(["h", "o", "i"], interval=0.4)
    pyautogui.hotkey("ctrl", "home")
    time.sleep(1)

    # STEP 6 - save with today's date in the filename (F12 = Save As).
    log(f"STEP 6: Saving as {xlsx_path} ...")
    pyautogui.press("f12")
    save_box = wait_for_window("Save As", timeout=WINDOW_TIMEOUT)
    focus_window(save_box, "Save As", maximise=False)
    time.sleep(1)                                      # the filename box is ready a moment later
    pyautogui.hotkey("alt", "n")                       # jump to the "File name" box
    pyautogui.hotkey("ctrl", "a")
    pyautogui.write(xlsx_path, interval=TYPE_INTERVAL)
    pyautogui.press("enter")

    # SAVE CHECK: wait until the file really exists on disk.
    end_time = time.time() + SAVE_TIMEOUT
    while not os.path.exists(xlsx_path):
        if time.time() > end_time:
            stop("Excel did not save the file in time.")
        time.sleep(1)
    log("File saved.")

    # STEP 7 - screenshot of the final sheet (only the Excel window).
    log("STEP 7: Taking a screenshot of the final sheet...")
    file_title = os.path.splitext(os.path.basename(xlsx_path))[0]
    excel = wait_for_window(file_title, timeout=WINDOW_TIMEOUT)  # title now shows the saved file name
    focus_window(excel, file_title)
    time.sleep(1.5)                                    # let Excel finish redrawing

    screen_w, screen_h = pyautogui.size()
    left, top = max(excel.left, 0), max(excel.top, 0)  # a maximised window can start at -8,-8
    width = min(excel.width, screen_w - left)
    height = min(excel.height, screen_h - top)
    pyautogui.screenshot(png_path, region=(left, top, width, height))
    log(f"Screenshot saved: {png_path}")


def main():
    run_time = datetime.now()                          # date & time generated at run time
    date_str = run_time.strftime("%Y-%m-%d")           # YYYY-MM-DD for the file names
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    xlsx_path = os.path.join(OUTPUT_DIR, f"daily_report_{date_str}.xlsx")
    png_path = os.path.join(OUTPUT_DIR, f"daily_report_{date_str}.png")

    log("Daily report bot starting in 5 seconds - hands off the mouse and keyboard!")
    time.sleep(5)                                      # time to take your hands off

    top_stocks = get_stock_data_from_chrome()
    if not top_stocks:
        stop("no stock data was found, so no report was made.")

    write_report_in_excel(top_stocks, run_time, xlsx_path, png_path)

    log("DONE! Your report is ready:")
    log(f"  Excel file : {xlsx_path}")
    log(f"  Screenshot : {png_path}")


if __name__ == "__main__":
    try:
        main()
    except pyautogui.FailSafeException:
        log("STOPPED: you moved the mouse to the top-left corner (fail-safe).")
    except KeyboardInterrupt:
        log("STOPPED: you pressed Ctrl+C.")
