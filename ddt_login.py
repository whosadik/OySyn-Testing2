import os
import time
from dataclasses import dataclass
from pathlib import Path
from typing import List

from openpyxl import load_workbook, Workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

START_URL = "https://oysyn.kz/ru/document/create/"  # редиректит на логин, если не авторизован :contentReference[oaicite:6]{index=6}

Path("screenshots").mkdir(exist_ok=True)
Path("data").mkdir(exist_ok=True)

@dataclass
class TestRow:
    tc_id: str
    username: str
    password: str
    expected: str  # LOGIN_SUCCESS / LOGIN_FAIL

def read_excel(path: str) -> List[TestRow]:
    wb = load_workbook(path)
    ws = wb["login"]
    rows = []
    header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    idx = {name: header.index(name) for name in header}

    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or not r[idx["tc_id"]]:
            continue
        rows.append(TestRow(
            tc_id=str(r[idx["tc_id"]]),
            username=str(r[idx["username"]]),
            password=str(r[idx["password"]]),
            expected=str(r[idx["expected"]]),
        ))
    return rows

def write_results(rows_out, out_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "results"
    ws.append(["tc_id", "username", "expected", "actual", "status", "error"])
    for item in rows_out:
        ws.append(item)
    wb.save(out_path)

def find_first(driver, candidates):
    last_err = None
    for by, value in candidates:
        try:
            el = WebDriverWait(driver, 5).until(EC.presence_of_element_located((by, value)))
            return el
        except Exception as e:
            last_err = e
    raise last_err

def make_local_driver(browser: str):
    browser = browser.lower()
    if browser == "chrome":
        opts = webdriver.ChromeOptions()
        # opts.add_argument("--headless=new")  # включи, если надо без окна
        return webdriver.Chrome(options=opts)
    if browser == "firefox":
        opts = webdriver.FirefoxOptions()
        # opts.add_argument("-headless")
        return webdriver.Firefox(options=opts)
    raise ValueError("browser must be chrome or firefox")

def make_browserstack_driver(browser: str):
    # BrowserStack W3C capabilities (bstack:options) :contentReference[oaicite:7]{index=7}
    user = os.getenv("BROWSERSTACK_USERNAME")
    key = os.getenv("BROWSERSTACK_ACCESS_KEY")
    if not user or not key:
        raise RuntimeError("Set BROWSERSTACK_USERNAME and BROWSERSTACK_ACCESS_KEY env vars")

    browser = browser.lower()
    if browser == "chrome":
        options = webdriver.ChromeOptions()
        options.set_capability("browserName", "Chrome")
    elif browser == "firefox":
        options = webdriver.FirefoxOptions()
        options.set_capability("browserName", "Firefox")
    else:
        raise ValueError("browser must be chrome or firefox")

    options.set_capability("browserVersion", "latest")
    options.set_capability("bstack:options", {
        "os": "Windows",
        "osVersion": "11",
        "sessionName": "OySyn DDT Login",
        "buildName": "Assignment6-DDT",
    })

    return webdriver.Remote(
        command_executor=f"https://{user}:{key}@hub-cloud.browserstack.com/wd/hub",
        options=options
    )

def run_one_case(driver, row: TestRow):
    driver.delete_all_cookies()
    driver.get(START_URL)

    # Ждём, что нас кинет на /accounts/login/ (или останемся там)
    WebDriverWait(driver, 10).until(lambda d: "accounts/login" in d.current_url)

    # Находим поля логина/пароля максимально “живуче”
    login_input = find_first(driver, [
        (By.NAME, "login"),
        (By.NAME, "username"),
        (By.CSS_SELECTOR, "input[type='text']"),
        (By.CSS_SELECTOR, "input[type='email']"),
    ])
    pass_input = find_first(driver, [
        (By.NAME, "password"),
        (By.CSS_SELECTOR, "input[type='password']"),
    ])

    login_input.clear()
    login_input.send_keys(row.username)
    pass_input.clear()
    pass_input.send_keys(row.password)

    submit_btn = find_first(driver, [
        (By.CSS_SELECTOR, "button[type='submit']"),
        (By.XPATH, "//button[contains(., 'Войти')]"),
        (By.XPATH, "//input[@type='submit']"),
    ])

    submit_btn.click()

    WebDriverWait(driver, 10).until(lambda d: d.execute_script("return document.readyState") == "complete")

    driver.get(START_URL)
    WebDriverWait(driver, 10).until(
        lambda d: ("/ru/accounts/login" in d.current_url) or ("/ru/payments/purchase/" in d.current_url)
    )

    if "/ru/accounts/login" in driver.current_url:
        return "LOGIN_FAIL"
    return "LOGIN_SUCCESS"


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--browser", default="chrome", choices=["chrome", "firefox"])
    ap.add_argument("--remote", default="local", choices=["local", "browserstack"])
    ap.add_argument("--excel", default="data/testdata.xlsx")
    args = ap.parse_args()

    data = read_excel(args.excel)
    results = []

    driver = None
    try:
        driver = make_local_driver(args.browser) if args.remote == "local" else make_browserstack_driver(args.browser)
        driver.set_window_size(1400, 900)

        for row in data:
            err = ""
            status = "FAILED"
            actual = "LOGIN_FAIL"
            try:
                actual = run_one_case(driver, row)
                status = "PASSED" if actual == row.expected else "FAILED"
            except Exception as e:
                err = repr(e)

            if status == "FAILED":
                png = Path("screenshots") / f"{row.tc_id}_{args.browser}_{args.remote}.png"
                try:
                    driver.save_screenshot(str(png))
                except Exception:
                    pass

            results.append([row.tc_id, row.username, row.expected, actual, status, err])

        out_path = "data/results.xlsx"
        write_results(results, out_path)
        print(f"Saved results: {out_path}")
        for r in results:
            print(r)
    finally:
        if driver:
            driver.quit()

if __name__ == "__main__":
    main()
