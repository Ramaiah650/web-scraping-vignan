"""Vignan ERP student portal scraper."""

from __future__ import annotations

import re
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from playwright.sync_api import Page, sync_playwright

PORTAL_URL = "https://erp.vignan.ac.in/student/"
LOGOUT_URL = "https://erp.vignan.ac.in/student/logout.jsp"
PROFILE_URL = "https://erp.vignan.ac.in/student/profile.jsp"
REPORT_URL = "https://erp.vignan.ac.in/student/reportall.jsp"
HIGHER_ED_URL = "https://erp.vignan.ac.in/student/hoghereducation.jsp"

FIELDS = [
    "Name",
    "College Name",
    "College Location",
    "Year Of Passing",
    "School Name",
    "School Location",
]

OPTIONAL_EMPTY_FIELDS = {"Year Of Passing"}

EXTRACT_JS = """
(label) => {
    const normalize = (value) =>
        (value || "").replace(/\\s+/g, " ").trim().toLowerCase();

    const target = normalize(label);
    const isMatch = (text) => {
        const normalized = normalize(text);
        return normalized === target || normalized === target + ":" || normalized.startsWith(target + " ");
    };

    const readControlValue = (element) => {
        if (!element) return "";
        const tag = element.tagName;
        if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") {
            return (element.value || element.textContent || "").trim();
        }
        return (element.innerText || element.textContent || "").trim();
    };

    const cleanValue = (value) => {
        const trimmed = (value || "").trim();
        return trimmed === "-" ? "" : trimmed;
    };

    const isUsefulValue = (value, labelText) => {
        const normalized = normalize(value);
        return (
            normalized &&
            normalized !== ":" &&
            normalized !== normalize(labelText)
        );
    };

    for (const row of document.querySelectorAll("tr")) {
        const cells = Array.from(row.querySelectorAll("td, th"));
        for (let index = 0; index < cells.length - 1; index += 1) {
            if (!isMatch(cells[index].innerText)) continue;

            for (let nextIndex = index + 1; nextIndex < cells.length; nextIndex += 1) {
                const next = cells[nextIndex];
                const input = next.querySelector("input, textarea, select");
                const value = input ? readControlValue(input) : readControlValue(next);
                if (isUsefulValue(value, cells[index].innerText)) {
                    return cleanValue(value);
                }
            }
        }
    }

    for (const element of document.querySelectorAll("label, b, strong, td, th, span, div, p")) {
        if (!isMatch(element.innerText)) continue;

        const directInput = element.querySelector("input:not([type='hidden']), textarea, select");
        if (directInput) {
            const value = readControlValue(directInput);
            if (value) return value;
        }

        const sibling = element.nextElementSibling;
        if (sibling) {
            const siblingInput = sibling.querySelector("input:not([type='hidden']), textarea, select");
            const value = siblingInput ? readControlValue(siblingInput) : readControlValue(sibling);
            if (value && normalize(value) !== normalize(element.innerText)) return value;
        }

        const parent = element.parentElement;
        if (parent) {
            for (const input of parent.querySelectorAll("input:not([type='hidden']), textarea, select")) {
                const value = readControlValue(input);
                if (value && normalize(value) !== normalize(element.innerText)) return value;
            }
        }
    }

    return "";
}
"""


@dataclass
class ScrapeResult:
    registration_no: str
    status: str
    message: str = ""
    data: dict[str, str] = field(default_factory=dict)


def normalize_reg(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]
    return text


def detect_reg_column(df: pd.DataFrame) -> str:
    preferred = [
        "reg",
        "reg no",
        "regno",
        "registration",
        "registration no",
        "registration number",
        "register no",
        "roll no",
        "roll number",
        "student id",
    ]
    columns = {str(col).strip().lower(): col for col in df.columns}
    for name in preferred:
        if name in columns:
            return columns[name]
    return df.columns[0]


def read_registration_numbers(excel_path: Path) -> list[str]:
    df = pd.read_excel(excel_path)
    if df.empty:
        raise ValueError(f"No rows found in {excel_path}")

    column = detect_reg_column(df)
    regs: list[str] = []
    seen: set[str] = set()
    for value in df[column].tolist():
        reg = normalize_reg(value)
        if reg and reg not in seen:
            seen.add(reg)
            regs.append(reg)
    if not regs:
        raise ValueError(f"No registration numbers found in column '{column}'")
    return regs


def logout_if_needed(page: Page) -> None:
    if is_login_page(page):
        return
    try:
        page.goto(LOGOUT_URL, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(800)
    except Exception:
        pass


def is_login_page(page: Page) -> bool:
    url = page.url.lower()
    if "signin" in url:
        return True
    return page.locator('form[action*="login"]').count() > 0


def login_student(page: Page, reg_no: str) -> tuple[bool, str]:
    page.goto(PORTAL_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector('input[name="user"]', timeout=30000)
    page.select_option('select[name="usertype"]', "Parent")
    page.fill('input[name="user"]', reg_no)
    page.fill('input[name="pwd"]', reg_no)

    dialog_messages: list[str] = []
    seen_dialogs: set[str] = set()

    def handle_dialog(dialog) -> None:
        message = dialog.message.strip()
        if message in seen_dialogs:
            return
        seen_dialogs.add(message)
        dialog_messages.append(message)
        try:
            dialog.accept()
        except Exception:
            pass

    page.on("dialog", handle_dialog)
    try:
        page.click('input[type="submit"]')
        page.wait_for_load_state("domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)
    finally:
        page.remove_listener("dialog", handle_dialog)

    if dialog_messages:
        message = " | ".join(dialog_messages)
        lowered = message.lower()
        if any(
            token in lowered
            for token in (
                "wrong pass",
                "wrongpass",
                "worng pass",
                "worngpass",
                "incorrect password",
                "invalid password",
            )
        ):
            return False, message
        if "not exist" in lowered:
            return False, message
        if "invalid" in lowered:
            return False, message
        return False, message

    if is_login_page(page):
        return False, "Login failed"

    return True, "Login successful"


def extract_field(page: Page, label: str) -> str:
    try:
        value = page.evaluate(EXTRACT_JS, label)
        return str(value or "").strip()
    except Exception:
        return ""


def field_label_on_page(page: Page, label: str) -> bool:
    try:
        return page.locator("b", has_text=label).count() > 0
    except Exception:
        return False


def format_excel_sheet(output_path: Path) -> None:
    workbook = load_workbook(output_path)
    worksheet = workbook.active

    for cell in worksheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for column_index, column_cells in enumerate(worksheet.columns, start=1):
        column_letter = get_column_letter(column_index)
        max_length = len(str(worksheet[f"{column_letter}1"].value or ""))

        for cell in column_cells:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))

        worksheet.column_dimensions[column_letter].width = min(max(max_length + 6, 20), 55)

    worksheet.row_dimensions[1].height = 24
    for row_index in range(2, worksheet.max_row + 1):
        worksheet.row_dimensions[row_index].height = 22

    workbook.save(output_path)


def save_results_df(df: pd.DataFrame, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)

    for attempt in range(3):
        try:
            df.to_excel(output_path, index=False, engine="openpyxl")
            format_excel_sheet(output_path)
            return
        except PermissionError:
            if attempt < 2:
                print(
                    f"\nPlease close '{output_path.name}' in Excel. "
                    f"Retrying in 2 seconds..."
                )
                time.sleep(2)
                continue
            raise PermissionError(
                f"Cannot write to {output_path}. Close the file in Excel and run again."
            ) from None


def extract_fields_from_pages(page: Page) -> dict[str, str]:
    results: dict[str, str] = {name: "" for name in FIELDS}
    pages_to_visit = [PROFILE_URL, HIGHER_ED_URL, REPORT_URL]

    for url in pages_to_visit:
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(1200)

        if is_login_page(page):
            continue

        for field_name in FIELDS:
            if results[field_name]:
                continue
            value = extract_field(page, field_name)
            if value:
                results[field_name] = value
            elif field_name in OPTIONAL_EMPTY_FIELDS and field_label_on_page(page, field_name):
                results[field_name] = ""

        required_done = all(
            results[name] for name in FIELDS if name not in OPTIONAL_EMPTY_FIELDS
        )
        if required_done:
            break

    return results


def scrape_registration(
    page: Page,
    reg_no: str,
    delay_seconds: float = 1.0,
) -> ScrapeResult:
    logged_in, message = login_student(page, reg_no)
    if not logged_in:
        return ScrapeResult(registration_no=reg_no, status="skipped", message=message)

    data = extract_fields_from_pages(page)
    missing = [
        name
        for name, value in data.items()
        if not value and name not in OPTIONAL_EMPTY_FIELDS
    ]
    status = "success" if not missing else "partial"
    detail = "Collected all fields" if not missing else f"Missing: {', '.join(missing)}"

    time.sleep(delay_seconds)
    return ScrapeResult(
        registration_no=reg_no,
        status=status,
        message=detail,
        data=data,
    )


def scrape_from_excel(
    input_path: Path,
    output_path: Path,
    headless: bool = True,
    delay_seconds: float = 1.0,
) -> pd.DataFrame:
    registrations = read_registration_numbers(input_path)
    rows: list[dict[str, str]] = []
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=headless)
        context = browser.new_context(ignore_https_errors=True)
        page = context.new_page()

        for index, reg_no in enumerate(registrations, start=1):
            print(f"[{index}/{len(registrations)}] Processing {reg_no}...")
            try:
                result = scrape_registration(page, reg_no, delay_seconds=delay_seconds)
            except Exception as exc:
                result = ScrapeResult(
                    registration_no=reg_no,
                    status="error",
                    message=str(exc),
                )

            row = {
                "Registration No": result.registration_no,
                "Name": result.data.get("Name", ""),
                "Status": result.status,
                "Message": result.message,
                "College Name": result.data.get("College Name", ""),
                "College Location": result.data.get("College Location", ""),
                "Year Of Passing": result.data.get("Year Of Passing", ""),
                "School Name": result.data.get("School Name", ""),
                "School Location": result.data.get("School Location", ""),
            }
            rows.append(row)
            print(f"  -> {result.status}: {result.message}")
            logout_if_needed(page)

            save_results_df(pd.DataFrame(rows), output_path)

        browser.close()

    return pd.DataFrame(rows)
