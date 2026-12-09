import pyautogui
import pygetwindow
import pyperclip
import re
import time
from datetime import datetime
from pathlib import Path

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 1.0

## Open chrome and go to https://www.google.com/finance/quote/NIFTY_50:INDEXNSE website and get the Nifty50 current value 
print("Opening Chrome and navigating to Google Finance...")
pyautogui.hotkey('win', 'r')  # Open Run dialog
time.sleep(1)
pyautogui.typewrite("chrome https://www.google.com/finance/quote/NIFTY_50:INDEXNSE")
pyautogui.press('enter')
time.sleep(5)

pyautogui.hotkey("ctrl", "a")
pyautogui.hotkey("ctrl", "c")
time.sleep(0.5)
page_text = pyperclip.paste()

match = re.search(r"NIFTY\s*50\s+([\d,]+\.\d{2})", page_text, re.IGNORECASE)
if match is None:
    raise RuntimeError(f"Could not find the NIFTY 50 value in copied page text: {page_text[:500]!r}")

print(f"NIFTY 50: {match.group(1)}")

now = datetime.now()
report_date = now.strftime("%Y-%m-%d")
output_dir = Path(__file__).resolve().parent
workbook_path = output_dir / f"daily_report_{report_date}.xlsx"
screenshot_path = output_dir / f"daily_report_{report_date}.png"
if workbook_path.exists() or screenshot_path.exists():
    raise FileExistsError(
        f"Refusing to overwrite today's report or screenshot: {workbook_path} / {screenshot_path}"
    )

timestamp = now.strftime("%Y-%m-%d %H:%M:%S")
row = f"{timestamp}\tNIFTY 50\t{match.group(1)}"

print("Opening Excel and entering the NIFTY 50 row...")
pyautogui.hotkey("win", "r")
time.sleep(1)
pyautogui.write("excel")
pyautogui.press("enter")
time.sleep(5)
pyautogui.press("enter")
time.sleep(5)
pyautogui.hotkey("ctrl", "home")
pyperclip.copy(row)
pyautogui.hotkey("ctrl", "v")
pyautogui.hotkey("ctrl", "home")
pyautogui.hotkey("ctrl", "shift", "right")
pyautogui.hotkey("alt", "h")
pyautogui.press("o")
pyautogui.press("i")

pyautogui.press("f12")
time.sleep(2)
pyautogui.hotkey("ctrl", "a")
pyperclip.copy(str(workbook_path))
pyautogui.hotkey("ctrl", "v")
pyautogui.press("enter")
time.sleep(3)
if not workbook_path.is_file():
    raise RuntimeError(f"Excel did not save the report to {workbook_path}")

pyautogui.hotkey("ctrl", "home")
pyautogui.hotkey("win", "up")
time.sleep(1)
pyautogui.screenshot().save(str(screenshot_path))
if not screenshot_path.is_file():
    raise RuntimeError(f"Could not save the Excel screenshot to {screenshot_path}")

excel_windows = pygetwindow.getWindowsWithTitle(workbook_path.name)
if not excel_windows:
    raise RuntimeError(f"Could not find the Excel window for {workbook_path.name}")

excel_windows[0].activate()
time.sleep(1)
pyautogui.hotkey("alt", "f4")
time.sleep(1)

print(f"Excel report saved: {workbook_path}")
print(f"Screenshot saved: {screenshot_path}")

