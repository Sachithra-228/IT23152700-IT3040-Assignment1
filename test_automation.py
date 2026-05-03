from playwright.sync_api import sync_playwright
import openpyxl
import argparse


def run_test(excel_path, url):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    headers = [cell.value for cell in ws[1]]

    input_col = headers.index("Input") + 1
    expected_col = headers.index("Expected output") + 1

    actual_col = headers.index("Actual output") + 1 if "Actual output" in headers else len(headers) + 1
    status_col = headers.index("Status") + 1 if "Status" in headers else len(headers) + 2

    if "Actual output" not in headers:
        ws.cell(row=1, column=actual_col, value="Actual output")

    if "Status" not in headers:
        ws.cell(row=1, column=status_col, value="Status")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=100)
        page = browser.new_page()

        page.goto(url, wait_until="domcontentloaded")
        page.wait_for_timeout(5000)

        input_box = page.locator("textarea").nth(0)
        output_box = page.locator("textarea").nth(1)
        button = page.get_by_role("button", name="Transliterate")

        for i in range(2, ws.max_row + 1):
            input_text = ws.cell(row=i, column=input_col).value
            expected_text = ws.cell(row=i, column=expected_col).value

            if not input_text:
                continue

            input_text = str(input_text).strip()
            expected_text = str(expected_text).strip() if expected_text else ""

            print(f"Testing row {i}: {input_text}")

            # Clear input
            input_box.fill("")
            page.wait_for_timeout(500)

            # Get previous output before new test
            previous_output = output_box.input_value().strip()

            # Fill new input
            input_box.fill(input_text)
            page.wait_for_timeout(500)

            # Click transliterate
            button.click()

            # Wait until output changes from previous output
            actual_text = ""
            for _ in range(15):  # 15 x 1s = 15 seconds max wait
                page.wait_for_timeout(1000)
                current_output = output_box.input_value().strip()

                if current_output and current_output != previous_output:
                    actual_text = current_output
                    break

            # Fallback if output did not change
            if not actual_text:
                actual_text = output_box.input_value().strip()

            ws.cell(row=i, column=actual_col, value=actual_text)

            if expected_text:
                status = "PASS" if actual_text == expected_text else "FAIL"
            else:
                status = "COLLECTED"

            ws.cell(row=i, column=status_col, value=status)

            print(f" → {status}")

            wb.save(excel_path)

        browser.close()

    wb.save(excel_path)
    print("✅ Testing completed!")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--excel", required=True)
    parser.add_argument("--url", required=True)
    args = parser.parse_args()

    run_test(args.excel, args.url)