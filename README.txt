TVS Service History Scraper Setup Guide

windows key + R

chrome.exe --remote-debugging-port=9222 --user-data-dir="C:\temp\chrome_debug"

https://www.advantagetvs.in/LiteApp/session/signin

venv/Scripts/activate

python main.py



--------------------------------------------------------------------------------
                     STEP 1: Install Python and ChromeDriver
--------------------------------------------------------------------------------
Download and install Python (3.10 or above):
https://www.python.org/downloads/

IMPORTANT:
✔ During install, check "Add Python to PATH"

ChromeDriver:
Select the stable version for error free code execution

https://googlechromelabs.github.io/chrome-for-testing/#stable

--------------------------------------------------------------------------------
STEP 2: Install Dependencies
--------------------------------------------------------------------------------
Open Command Prompt inside this folder and run:

pip install -r requirements.txt

--------------------------------------------------------------------------------
STEP 3: Setup Chrome Debug Mode
--------------------------------------------------------------------------------
Close all Chrome windows.

Run this command in CMD:

chrome.exe --remote-debugging-port=9222 --user-data-dir="C:\temp\chrome_debug"

--------------------------------------------------------------------------------
STEP 4: Login to Website
--------------------------------------------------------------------------------
Open:
https://www.advantagetvs.in/LiteApp/session/signin

Login manually.

Then go to:
Vehicle Service History page

--------------------------------------------------------------------------------
STEP 5: Run Script
--------------------------------------------------------------------------------
In terminal:

python main.py

--------------------------------------------------------------------------------
NOTES:
--------------------------------------------------------------------------------
- Input file: input.xlsx (column A = Registration No)
- Output file: output.xlsx will be generated with Dealership name, Last Date, KMs ran
- Do NOT close Chrome while script runs
--------------------------------------------------------------------------------


admin
pwd

