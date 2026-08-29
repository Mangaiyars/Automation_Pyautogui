import re
import pyperclip
import openpyxl
from datetime import datetime
import pyautogui
import time
import subprocess
import sys
import os

# --- Configuration ---
BBC_TECH_URL = "https://www.bbc.com/technology/intelligence-revolution"
CLIPBOARD_RETRY = 5        # number of times to check clipboard
CLIPBOARD_WAIT = 1.0       # seconds between clipboard checks
CHROME_LAUNCH_WAIT = 4.0   # seconds to wait after launching Chrome

def open_chrome_new_window(url: str):
    """
    Open Chrome in a new window with the given URL.
    Uses a platform-appropriate command for Windows.
    This avoids using the Run dialog and reduces accidental focus issues.
    """
    if sys.platform.startswith("win"):
        # Use start to open a new Chrome window on Windows
        # The 'start' command is a shell builtin, so shell=True is required.
        # --new-window ensures a new window is created instead of a new tab.
        cmd = f'start chrome --new-window "{url}"'
        subprocess.Popen(cmd, shell=True)
    else:
        # Fallback: try to open with the default browser on other platforms
        try:
            if sys.platform == "darwin":
                subprocess.Popen(["open", url])
            else:
                subprocess.Popen(["xdg-open", url])
        except Exception:
            # Last resort: print instruction for manual open
            print("Please open the URL manually:", url)

def copy_page_to_clipboard_via_gui(retries=CLIPBOARD_RETRY, wait_between=CLIPBOARD_WAIT):
    """
    Assumes a Chrome window with the page is focused.
    Sends Ctrl+A, Ctrl+C to copy the page content and returns clipboard text.
    Retries if clipboard is empty.
    """
    for attempt in range(1, retries + 1):
        # Select all and copy
        pyautogui.hotkey("ctrl", "a")
        time.sleep(1)
        pyautogui.hotkey("ctrl", "c")
        time.sleep(wait_between)

        text = pyperclip.paste()
        if text and len(text.strip()) > 0:
            return text
        # If clipboard empty, wait and retry
        time.sleep(wait_between)
    return ""

def extract_top_headline_from_html(page_text: str) -> str:
    """
    Extracts the top headline from HTML/text by targeting <h2> and <h3> tags.
    Returns 'No headline found' if nothing matches.
    """
    if not page_text:
        return "No headline found"

    candidates = re.findall(r'<h[23][^>]*>(.*?)</h[23]>', page_text, re.DOTALL | re.IGNORECASE)
    for raw in candidates:
        text = re.sub(r'<.*?>', '', raw).strip()
        # Filter out short or navigation-like text
        if text and len(text) > 20:
            return text
    # Fallback: try a looser pattern on plain text (lines that look like headlines)
    lines = [line.strip() for line in page_text.splitlines() if line.strip()]
    for line in lines:
        if len(line) > 30 and line[0].isupper():
            return line
    return "No headline found"

def generate_comment(headline: str) -> str:
    """
    Simple rule-based comment generator.
    """
    h = headline.lower()
    if "robot" in h or "robots" in h:
        return "Robots are not functioning as per expectations"
    if "ai" in h or "artificial intelligence" in h:
        return "AI technology is evolving rapidly"
    if "nasa" in h or "space" in h:
        return "Space exploration continues to advance"
    return "This headline reflects current tech trends"

def write_news_to_excel(headline: str):
    """
    Writes a single row (no headers) with columns:
    Date&Time (DD-MM-YYYY HH:MM) | Headline | Comments
    Filename includes date: daily_newsreport_YYYY-MM-DD.xlsx
    """
    current_date = datetime.now().strftime("%Y-%m-%d")
    current_time = datetime.now().strftime("%d-%m-%Y %H:%M")
    filename = f"daily_newsreport_{current_date}.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Daily News"

    ws.cell(row=1, column=1, value=current_time)
    ws.cell(row=1, column=2, value=headline)
    ws.cell(row=1, column=3, value=generate_comment(headline))

    wb.save(filename)
    print(f"Top headline written to {filename}")
    pyautogui.alert(f"Top headline written to {filename}")
    
def main(interactive_open=True, do_typing=False):
    """
    Main flow:
    - Optionally open Chrome in a new window and navigate to BBC Technology.
    - Copy page content from clipboard (retries).
    - Extract top headline and write to Excel.
    - Optionally simulate typing the row.
    """
    if interactive_open:
        open_chrome_new_window(BBC_TECH_URL)
        time.sleep(CHROME_LAUNCH_WAIT)

    # Copy page HTML/text from clipboard via GUI actions
    page_text = copy_page_to_clipboard_via_gui()
    if not page_text:
        print("Clipboard is empty after retries. Make sure the page is open and try again.")
        return

    headline = extract_top_headline_from_html(page_text)
    if headline == "No headline found":
        print("Could not find a headline in the copied content.")
        # Still write a file with the fallback message
    write_news_to_excel(headline)
    

if __name__ == "__main__":
    # By default: open Chrome, copy, extract, write Excel, do not auto-type
    main(interactive_open=True) 
