import copy
import re
import time
import pandas as pd
import openpyxl
from openpyxl import load_workbook
from datetime import datetime

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException,
    ElementClickInterceptedException, StaleElementReferenceException,
    ElementNotInteractableException,
)

# -----------------------------------------------
# CONFIGURATION
# -----------------------------------------------
AIRWAVE_URL  = "https://airwave.abs-preprod-b.azt-itmpaal-preprod.ase2.aws.aztec.cloud.allianz"
USERNAME     = "testall"
PASSWORD     = "12121212"

CLAIMS_INPUT = "input.xlsx"
INPUT_XLSX   = "Claims_ExecutionLog.xlsx"
INPUT_SHEET  = "Test exe Log - Claims"
OUTPUT_XLSX  = f"Claims_Output_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

WAIT_TIMEOUT = 20
# -----------------------------------------------


def read_claims_from_input(path: str) -> list[dict]:
    df = pd.read_excel(path, header=0, dtype=str)
    df.columns = [c.strip().lower() for c in df.columns]
    claims = []
    for _, row in df.iterrows():
        year   = str(row.get("claim year", "")).strip()
        number = str(row.get("claim number", "")).strip()
        if year and number and year.lower() != "nan" and number.lower() != "nan":
            year   = year.split(".")[0]
            number = number.split(".")[0]
            claims.append({
                "year":         year,
                "claim_number": number,
                "label":        f"{year} {number}",
                "claim_type":   "",
            })
    return claims


def setup_driver() -> webdriver.Edge:
    from selenium.webdriver.edge.options import Options
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-notifications")
    return webdriver.Edge(options=opts)


def dismiss_overlay(driver):
    try:
        overlay = driver.find_element(By.CSS_SELECTOR, ".cdk-overlay-backdrop")
        driver.execute_script("arguments[0].click();", overlay)
        time.sleep(0.5)
    except NoSuchElementException:
        pass


def wait_click(driver, by, selector, timeout=WAIT_TIMEOUT):
    el = WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((by, selector)))
    try:
        el.click()
    except (ElementClickInterceptedException, ElementNotInteractableException):
        dismiss_overlay(driver)
        time.sleep(0.5)
        el = WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((by, selector)))
        driver.execute_script("arguments[0].click();", el)
    return el


def wait_visible(driver, by, selector, timeout=WAIT_TIMEOUT):
    return WebDriverWait(driver, timeout).until(EC.visibility_of_element_located((by, selector)))


def login(driver):
    driver.get(AIRWAVE_URL)
    wait_visible(driver, By.ID, "username")
    driver.find_element(By.ID, "username").send_keys(USERNAME)
    driver.find_element(By.ID, "password").send_keys(PASSWORD)
    wait_click(driver, By.ID, "kc-login")
    WebDriverWait(driver, WAIT_TIMEOUT).until(EC.url_changes(AIRWAVE_URL + "/login"))
    print("[OK] Logged in")


def navigate_to_advanced_search(driver):
    driver.get(AIRWAVE_URL)
    time.sleep(3)
    dismiss_overlay(driver)
    wait_click(driver, By.XPATH, "//*[contains(text(),'Advanced Search')]")
    time.sleep(1)
    print("[OK] Opened Advanced Search")


def _input_for_label(driver, label_text):
    label = driver.find_element(By.XPATH, f"//label[contains(.,'{label_text}')]")
    return driver.find_element(By.ID, label.get_attribute("for"))


def search_claim(driver, year: str, claim_number: str):
    dismiss_overlay(driver)
    time.sleep(2)
    print(f"  [DBG] URL in search_claim: {driver.current_url}")

    labels = driver.find_elements(By.XPATH, "//label")
    print(f"  [DBG] labels on page: {[l.text.strip() for l in labels[:10]]}")

    def get_interactable_year_field(d):
        try:
            el = _input_for_label(d, "Claim year")
            if el.is_displayed() and el.is_enabled():
                return el
        except Exception:
            pass
        return False

    year_field = WebDriverWait(driver, WAIT_TIMEOUT).until(get_interactable_year_field)
    driver.execute_script("arguments[0].scrollIntoView(true);", year_field)
    driver.execute_script("arguments[0].focus();", year_field)
    year_field.clear()
    year_field.send_keys(year)

    claim_field = _input_for_label(driver, "Claim number")
    claim_field.clear()
    claim_field.send_keys(claim_number)

    wait_click(driver, By.XPATH, "//*[contains(text(),'Search for Claim')]")
    time.sleep(1.5)
    print(f"  [OK] Searched for {year} / {claim_number}")


def scrape_class_from_results(driver) -> str:
    try:
        WebDriverWait(driver, WAIT_TIMEOUT).until(
            EC.presence_of_element_located((By.XPATH, "//table[.//th]"))
        )
        headers = [h.text.strip().lower() for h in driver.find_elements(By.XPATH, "//table[.//th]//th")]
        idx_class = _col_idx(headers, ["class"])
        if idx_class is not None:
            rows = driver.find_elements(By.XPATH, "//table[.//th]//tbody/tr")
            if rows:
                cells = rows[0].find_elements(By.TAG_NAME, "td")
                if idx_class < len(cells):
                    val = cells[idx_class].text.strip()
                    if val:
                        print(f"  [OK] Class from results: {val}")
                        return val
    except Exception:
        pass
    print("  [WARN] Could not read Class from results")
    return ""


def open_claim_file(driver):
    time.sleep(2)
    original_handles = set(driver.window_handles)
    print(f"  [DBG] URL before Open File: {driver.current_url}")
    wait_click(driver, By.XPATH, "//button[contains(.,'Open File')]")
    time.sleep(2)
    print(f"  [DBG] URL after Open File: {driver.current_url}")
    print(f"  [DBG] window handles before={len(original_handles)}, after={len(driver.window_handles)}")
    new_handles = set(driver.window_handles) - original_handles
    if new_handles:
        driver.switch_to.window(new_handles.pop())
        print(f"  [DBG] switched to new tab, URL={driver.current_url}")
        print("  [OK] Opened claim file (new tab)")
    else:
        print("  [OK] Opened claim file")


def click_account_sidebar(driver):
    dismiss_overlay(driver)
    time.sleep(2)
    print(f"  [DBG] URL before Account click: {driver.current_url}")
    candidates = driver.find_elements(By.XPATH, "//*[contains(text(),'Account')]")
    print(f"  [DBG] 'Account' elements found: {len(candidates)}")
    for i, el in enumerate(candidates[:5]):
        print(f"    [{i}] tag={el.tag_name} text={repr(el.text[:40])} displayed={el.is_displayed()} enabled={el.is_enabled()}")
    wait_click(driver, By.XPATH, "//*[contains(text(),'Account')]")
    time.sleep(1)
    print("  [OK] Clicked Account sidebar")


def _parse_date(raw: str):
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y", "%d %b %Y"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            pass
    return raw


def _parse_float(raw: str):
    try:
        return float(re.sub(r"[,$\s]", "", raw.strip())) if raw.strip() else None
    except ValueError:
        return None


def _col_idx(headers: list[str], keywords: list[str]):
    for kw in keywords:
        for i, h in enumerate(headers):
            if kw in h:
                return i
    return None


def scrape_account_transactions(driver) -> list[dict]:
    time.sleep(2)
    WebDriverWait(driver, WAIT_TIMEOUT).until(
        EC.presence_of_element_located((By.XPATH, "//table[.//th]"))
    )

    headers = [h.text.strip().lower() for h in driver.find_elements(By.XPATH, "//table[.//th]//th")]
    idx_date     = _col_idx(headers, ["date"])
    idx_amount   = _col_idx(headers, ["amount"])
    idx_type     = _col_idx(headers, ["type", "description"])
    idx_currency = _col_idx(headers, ["currency"])
    idx_status   = _col_idx(headers, ["status"])

    transactions = []
    for tr in driver.find_elements(By.XPATH, "//table[.//th]//tbody/tr"):
        cells = tr.find_elements(By.TAG_NAME, "td")
        if not cells:
            continue

        def get(idx):
            return cells[idx].text.strip() if idx is not None and idx < len(cells) else ""

        def get_date_cell(idx):
            if idx is not None and idx < len(cells):
                inp = cells[idx].find_elements(By.TAG_NAME, "input")
                return inp[0].get_attribute("value") or "" if inp else cells[idx].text.strip()
            return ""

        date_raw   = get_date_cell(idx_date)
        amount_raw = get(idx_amount)
        if not date_raw and not amount_raw:
            continue

        transactions.append({
            "Date":     _parse_date(date_raw) if date_raw else None,
            "Amount":   _parse_float(amount_raw),
            "Currency": get(idx_currency),
            "Type":     get(idx_type),
            "Status":   get(idx_status),
            "GST": None, "ITC": None, "IAM": None, "DAM": None, "Actual": None,
        })

    transactions.sort(key=lambda x: (x["Date"] or datetime.min.date()))
    print(f"  [OK] Scraped {len(transactions)} account transactions")
    return transactions


def click_claim_tax_summary(driver):
    time.sleep(2)
    wait_click(driver, By.XPATH, "//*[contains(text(),'Claim Tax')]")
    time.sleep(2)
    print("  [OK] Clicked Claim Tax Summary")


def scrape_tax_summary(driver) -> list[dict]:
    time.sleep(2)
    WebDriverWait(driver, WAIT_TIMEOUT).until(
        EC.presence_of_element_located((By.XPATH, "//table[.//th]"))
    )

    headers = [h.text.strip().lower() for h in driver.find_elements(By.XPATH, "//table[.//th]//th")]
    idx_date    = _col_idx(headers, ["date"])
    idx_payment = _col_idx(headers, ["pay"])
    idx_gst     = _col_idx(headers, ["gs", "gst"])
    idx_itc     = _col_idx(headers, ["itc"])
    idx_iam     = _col_idx(headers, ["iam"])
    idx_dam     = _col_idx(headers, ["dam"])
    idx_actual  = _col_idx(headers, ["actual"])

    tax_lines = []
    for tr in driver.find_elements(By.XPATH, "//table[.//th]//tbody/tr"):
        cells = tr.find_elements(By.TAG_NAME, "td")
        if not cells:
            continue

        def get(idx):
            return cells[idx].text.strip() if idx is not None and idx < len(cells) else ""

        date_raw = get(idx_date)
        if not date_raw:
            continue

        tax_lines.append({
            "Date":    _parse_date(date_raw),
            "Payment": _parse_float(get(idx_payment)),
            "GST":     _parse_float(get(idx_gst)),
            "ITC":     _parse_float(get(idx_itc)),
            "IAM":     _parse_float(get(idx_iam)),
            "DAM":     _parse_float(get(idx_dam)),
            "Actual":  _parse_float(get(idx_actual)),
        })

    print(f"  [OK] Scraped {len(tax_lines)} tax summary lines")
    return tax_lines


def merge_tax_into_transactions(transactions: list[dict], tax_lines: list[dict]):
    already_matched = set()
    for tax in tax_lines:
        for i, txn in enumerate(transactions):
            if i in already_matched:
                continue
            if txn["Date"] == tax["Date"] and txn["Amount"] == tax["Payment"]:
                txn["GST"]    = tax["GST"]
                txn["ITC"]    = tax["ITC"]
                txn["IAM"]    = tax["IAM"]
                txn["DAM"]    = tax["DAM"]
                txn["Actual"] = tax["Actual"]
                already_matched.add(i)
                break


def write_output_excel(all_data: dict[str, tuple[str, list[dict]]], output_path: str):
    wb = load_workbook(INPUT_XLSX)
    ws = wb[INPUT_SHEET]

    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        for cell in row:
            cell.value = None

    def copy_row_style(dst_row):
        for c in range(1, 10):
            src = ws.cell(row=3, column=c)
            dst = ws.cell(row=dst_row, column=c)
            if src.has_style:
                dst.font          = copy.copy(src.font)
                dst.fill          = copy.copy(src.fill)
                dst.border        = copy.copy(src.border)
                dst.alignment     = copy.copy(src.alignment)
                dst.number_format = src.number_format

    current_row = 3
    for claim_label, (claim_class, transactions) in all_data.items():
        for txn_idx, txn in enumerate(transactions):
            copy_row_style(current_row)

            ws.cell(row=current_row, column=1).value = claim_label if txn_idx == 0 else None
            ws.cell(row=current_row, column=2).value = claim_class if txn_idx == 0 else None
            ws.cell(row=current_row, column=3).value = txn.get("Type")
            ws.cell(row=current_row, column=4).value = txn.get("Amount")
            ws.cell(row=current_row, column=5).value = txn.get("GST")
            ws.cell(row=current_row, column=6).value = txn.get("ITC")
            ws.cell(row=current_row, column=7).value = txn.get("IAM")
            ws.cell(row=current_row, column=8).value = txn.get("DAM")

            date_val = txn.get("Date")
            if isinstance(date_val, str):
                date_val = _parse_date(date_val)
            ws.cell(row=current_row, column=9).value         = date_val
            ws.cell(row=current_row, column=9).number_format = "DD/MM/YYYY"

            current_row += 1

    ws.freeze_panes = "A3"
    wb.save(output_path)
    print(f"\n[OK] Output written to: {output_path}")


def process_claim(driver, claim: dict) -> tuple[str, str, list[dict]]:
    print(f"\n--- Processing claim: {claim['label']} ---")
    navigate_to_advanced_search(driver)
    search_claim(driver, claim["year"], claim["claim_number"])
    claim_class = scrape_class_from_results(driver)
    open_claim_file(driver)
    click_account_sidebar(driver)
    transactions = scrape_account_transactions(driver)
    click_claim_tax_summary(driver)
    tax_lines = scrape_tax_summary(driver)
    merge_tax_into_transactions(transactions, tax_lines)
    return claim["label"], claim_class, transactions


def main():
    claims = read_claims_from_input(CLAIMS_INPUT)
    if not claims:
        print("No claims found in input.xlsx.")
        return
    print(f"Found {len(claims)} claim(s): {[c['label'] for c in claims]}")

    driver   = setup_driver()
    all_data = {}

    try:
        login(driver)
        for claim in claims:
            try:
                label, claim_class, transactions = process_claim(driver, claim)
                all_data[label] = (claim_class, transactions)
            except (TimeoutException, NoSuchElementException,
                    ElementClickInterceptedException, ElementNotInteractableException,
                    StaleElementReferenceException) as e:
                print(f"  [ERR] Error processing {claim['claim_number']}: {e}")
                all_data[claim["label"]] = ("", [])
    finally:
        driver.quit()

    write_output_excel(all_data, OUTPUT_XLSX)
    print("\nDone.")


if __name__ == "__main__":
    main()
