# Assignment 6 — Data-Driven & Cross-Browser Selenium Testing (OySyn)

## Overview

This project implements **Data-Driven Testing (DDT)** with **Selenium WebDriver** using an **Excel (.xlsx)** file as the data source.
The same login flow is executed for multiple datasets and results are written to a separate Excel report.

**Website under test:** https://oysyn.kz/ru/
**Protected page tested:** https://oysyn.kz/ru/document/create/

Cross-browser execution is done **locally** on:

- Google Chrome
- Mozilla Firefox

## Tech Stack

- Python 3
- Selenium WebDriver
- openpyxl

## Project Structure

assignment6/
data/
testdata.xlsx
results.xlsx
screenshots/
ddt_login.py
make_excel.py
requirements.txt
README.md
.gitignore

## Installation

### 1) Create and activate a virtual environment

**Windows (PowerShell):**

```powershell
cd assignment6
python -m venv .venv
.\.venv\Scripts\activate
2) Install dependencies
pip install -r requirements.txt
Test Data (DDT)
Input file: data/testdata.xlsx
Sheet: login
Columns:

tc_id

username

password

expected (LOGIN_SUCCESS or LOGIN_FAIL)

Output file: data/results.xlsx contains:

tc_id, username, expected, actual, status, error

Generate Excel Template (optional)
python make_excel.py
Then edit data/testdata.xlsx and insert valid test account credentials for the positive test case.

Test Logic (How PASS/FAIL is Determined)
The application may redirect to different pages after login, so success is not verified by a specific post-login URL.

Instead, the test verifies authentication by checking access to the protected URL:

Submit login form

Navigate again to: /ru/document/create/

Result:

if redirected to /ru/accounts/login/ → LOGIN_FAIL

if stays on /ru/document/create/ → LOGIN_SUCCESS

Run Tests (Local Cross-Browser)
Chrome
python ddt_login.py --remote local --browser chrome
Firefox
python ddt_login.py --remote local --browser firefox
Evidence / Artifacts
data/results.xlsx — PASS/FAIL for each dataset row

screenshots/*.png — saved automatically on FAILED cases

Screen recording (Windows) recommended for cross-browser proof (Chrome + Firefox)

Notes
Use a dedicated test account, not a personal account.

If a failure occurs, check data/results.xlsx for the error and screenshots/ for the screenshot.
```
