import os
import time
import glob
import shutil
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill


def process_excel(input_excel_path, output_excel_path):

    try:
        df = pd.read_excel(input_excel_path)
        df.columns = df.columns.str.strip()
        print("Excel Columns:", df.columns.tolist())
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    # Initialize columns with empty strings if they don't exist
    if 'Comment' not in df.columns or not hasattr(df['Comment'], 'fillna'):
        df['Comment'] = ''
    else:
        df['Comment'] = df['Comment'].fillna('')

    if 'Result Count' not in df.columns or not hasattr(df['Result Count'], 'fillna'):
        df['Result Count'] = ''
    else:
        df['Result Count'] = df['Result Count'].fillna('')

    download_dir = os.path.join(os.getcwd(), "downloads")
    os.makedirs(download_dir, exist_ok=True)

    chrome_options = Options()
    chrome_options.add_experimental_option("prefs", {
        "download.default_directory": download_dir,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    })
    chrome_options.add_argument("--start-maximized")

    driver = webdriver.Chrome(options=chrome_options)
    wait = WebDriverWait(driver, 20)

    try:
        for index, row in df.iterrows():

            search_query = str(row.get('Search Strategy', '')).strip()
            target_filename = str(row.get('File Name', '')).strip()


            # Skip row if Search Strategyor File Name is missing
            if (
                pd.isna(search_query) or not str(search_query).strip()
                or pd.isna(target_filename) or not str(target_filename).strip()
            ):
                print(f"Skipping row {index+2} — missing Search Strategy or File Name")
                df.at[index, 'Comment'] = ''
                df.at[index, 'Result Count'] = ''
                continue

            print(f"\nSearching for: {search_query}")
            driver.get("https://pubmed.ncbi.nlm.nih.gov/")

            try:
                search_box = wait.until(
                    EC.presence_of_element_located((By.ID, "id_term"))
                )
                search_box.clear()
                search_box.send_keys(search_query)
                search_box.send_keys(Keys.ENTER)
                time.sleep(2)

                results_amount_elements = driver.find_elements(By.CLASS_NAME, "results-amount")

                if results_amount_elements:
                    result_text = results_amount_elements[0].text
                    result_count = int(result_text.split()[0].replace(",", ""))
                    df.at[index, 'Result Count'] = result_count
                    df.at[index, 'Comment'] = f'Found {result_count} results'

                    if result_count == 0:
                        df.at[index, 'Comment'] = 'No results found'
                        continue

                    if result_count >= 1000:
                        df.at[index, 'Comment'] = '1000+ Results - Not Downloaded'
                        continue

                    print(f"Allowed results: {result_count}")

                    warnings = driver.find_elements(By.CLASS_NAME, "usa-alert-body")
                    quoted_warning_found = False

                    for w in warnings:
                        if "Quoted phrase not found" in w.text:
                            print("Quoted phrase warning — skipping")
                            df.at[index, 'Comment'] = 'Quoted phrase warning'
                            quoted_warning_found = True
                            break

                    if quoted_warning_found:
                        continue

                else:
                    full_text_links = driver.find_elements(By.CLASS_NAME, "full-text-links")
                    if full_text_links:
                        print("Single article page detected")
                        result_count = 1
                        df.at[index, 'Result Count'] = 1
                        df.at[index, 'Comment'] = 'Single article found'
                    else:
                        df.at[index, 'Comment'] = 'Unexpected page layout'
                        continue

            except Exception as e:
                if pd.isna(df.at[index, 'Comment']) or not str(df.at[index, 'Comment']).strip():
                    df.at[index, 'Comment'] = 'Search error - No results found'
                print(f"Search error: {e}")
                continue

            try:
                print("Save process started")

                save_btn = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//button[contains(text(),'Save')]"))
                )
                save_btn.click()
                time.sleep(3)

                if result_count == 1:
                    Select(
                        wait.until(
                            EC.presence_of_element_located((By.ID, "save-action-format"))
                        )
                    ).select_by_visible_text("PubMed")
                else:
                    wait.until(
                        EC.presence_of_element_located((By.ID, "save-action-selection"))
                    ).send_keys(Keys.DOWN + Keys.RETURN)

                    driver.find_element(By.ID, "save-action-format").send_keys(Keys.DOWN + Keys.RETURN)

                create_btn = wait.until(
                    EC.element_to_be_clickable(
                        (By.XPATH, "//button[contains(text(),'Create file')]")
                    )
                )
                create_btn.click()

                time.sleep(5)

                downloaded_files = glob.glob(os.path.join(download_dir, "pubmed-*.*"))

                if downloaded_files:
                    latest_file = max(downloaded_files, key=os.path.getctime)
                    new_path = os.path.join(download_dir, f"{target_filename}.txt")
                    shutil.move(latest_file, new_path)
                    if 'Downloaded' not in str(df.at[index, 'Comment']):
                        df.at[index, 'Comment'] = f'Downloaded {result_count} results' if 'results' in str(df.at[index, 'Comment']) else 'Downloaded'
                    print("Downloaded")
                else:
                    df.at[index, 'Comment'] = 'Download failed'

            except Exception as e:
                df.at[index, 'Comment'] = 'Download error'
                print(f"Download error: {e}")
                continue

    finally:
        driver.quit()
        
        df.drop(columns=["CT Search Strategy"], inplace=True, errors="ignore")

        df.to_excel(output_excel_path, index=False)

        wb = load_workbook(output_excel_path)
        ws = wb.active

        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")

        for col in ws[1]:
            col.font = header_font
            col.fill = header_fill
            ws.column_dimensions[col.column_letter].width = 20

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

        wb.save(output_excel_path)
        print("Excel saved successfully")


if __name__ == "__main__":
    process_excel("Pubs.xlsx", "Pubs_Updated.xlsx")
