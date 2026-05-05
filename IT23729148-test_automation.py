from playwright.sync_api import sync_playwright
import time
import openpyxl
from pathlib import Path

def run_test():
    excel_path = Path("Assignment 1 - Test cases.xlsx")
    
    if not excel_path.exists():
        print(f"Error: File '{excel_path}' not found.")
        return
    
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    
    INPUT_COL = 3
    EXPECTED_COL = 4
    ACTUAL_COL = 5
    STATUS_COL = 6
    
    print("Starting automation...")
    print("Browser will open. DO NOT close until finished.")
    
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=100)
        page = browser.new_page()
        page.goto("https://www.pixelssuite.com/chat-translator")
        time.sleep(5)

        # Select Chat Sinhala mode
        try:
            page.get_by_text("Transliteration").click()
            time.sleep(1)
            page.get_by_text("Chat Sinhala").click()
            time.sleep(2)
            print("Chat Sinhala mode selected!")
        except:
            print("Could not switch mode - continuing...")

        print("Starting 50 tests... (will take 10-15 minutes)\n")
        
        for row in range(2, 52):
            input_text = ws.cell(row, INPUT_COL).value
            if not input_text:
                continue
            
            print(f"[{row-1}/50] Testing: {str(input_text)[:50]}...")
            
            try:
                # Step 1: Click Clear button
                try:
                    clear_btn = page.get_by_text("Clear", exact=False).first
                    clear_btn.click()
                    time.sleep(1)
                except:
                    pass

                # Step 2: Fill input textarea
                input_box = page.locator('textarea').first
                input_box.click()
                time.sleep(0.3)
                input_box.fill('')
                time.sleep(0.3)
                input_box.fill(str(input_text))
                time.sleep(1)

                # Step 3: Click Transliterate button
                transliterate_btn = page.get_by_text('Transliterate', exact=False).first
                transliterate_btn.click()
                time.sleep(6)

                # Step 4: Try multiple ways to get output
                output = ""
                
                # Method 1: output textarea
                try:
                    output_box = page.locator('textarea').nth(1)
                    output = output_box.input_value()
                except:
                    pass
                
                # Method 2: last textarea
                if not output or output.strip() == '':
                    try:
                        output = page.locator('textarea').last.input_value()
                    except:
                        pass

                # Method 3: div with output text
                if not output or output.strip() == '':
                    try:
                        output = page.locator('#output, .output-text, [class*="output"]').first.inner_text()
                    except:
                        pass

                # Method 4: get all textareas and find non-empty one
                if not output or output.strip() == '':
                    try:
                        textareas = page.locator('textarea').all()
                        for ta in textareas:
                            val = ta.input_value()
                            if val and val.strip() and val.strip() != str(input_text).strip():
                                output = val
                                break
                    except:
                        pass

                # Method 5: check page content for Sinhala text
                if not output or output.strip() == '':
                    try:
                        # Get all text from right side panel
                        output = page.locator('.col-md-6').last.inner_text()
                        output = output.replace("Output (Sinhala)", "").replace("Transliterated Sinhala will appear here...", "").strip()
                    except:
                        pass

                if not output or output.strip() == '':
                    output = "NO_OUTPUT"

                print(f"  -> Got: {str(output)[:60]}")

                # Step 5: Save to Excel
                ws.cell(row, ACTUAL_COL).value = output
                
                expected = ws.cell(row, EXPECTED_COL).value
                if output and expected and str(output).strip() == str(expected).strip():
                    ws.cell(row, STATUS_COL).value = "PASS"
                    print(f"  -> STATUS: PASS")
                else:
                    ws.cell(row, STATUS_COL).value = "FAIL"
                    print(f"  -> STATUS: FAIL")
                
                wb.save(excel_path)
                time.sleep(1)
                
            except Exception as e:
                print(f"  -> ERROR: {e}")
                ws.cell(row, ACTUAL_COL).value = "ERROR"
                ws.cell(row, STATUS_COL).value = "FAIL"
                wb.save(excel_path)
        
        wb.save(excel_path)
        print(f"\n{'='*50}")
        print(f"COMPLETED! 50 tests done.")
        print(f"Check your Excel file!")
        print(f"{'='*50}")
        
        time.sleep(3)
        browser.close()

if __name__ == "__main__":
    run_test()