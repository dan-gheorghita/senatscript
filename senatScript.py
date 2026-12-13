from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# === CONFIGURABLE VARIABLES ===
SEARCH_YEAR = "2020"         # Change this to the desired year
START_PAGE = 1               # First page to scrape
END_PAGE = 83                # Last page to scrape (inclusive)
EXCEL_FILENAME = f"senat_legislatie_{SEARCH_YEAR}.xlsx"

# Set up Selenium WebDriver for Firefox (make sure geckodriver is in PATH)
driver = webdriver.Firefox()

try:
    # 1. Go to the website
    driver.get("https://www.senat.ro/legis/lista.aspx")

    # 2. Select year from dropdown
    select_elem = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.ID, "ctl00_B_Center_Lista_ddAni"))
    )
    select = Select(select_elem)
    select.select_by_visible_text(SEARCH_YEAR)

    # 3. Click the search button
    search_btn = driver.find_element(By.ID, "ctl00_B_Center_Lista_btnCauta2")
    search_btn.click()

    # Wait for 2 seconds before searching for the table
    time.sleep(2)

    data = []

    for page in range(START_PAGE, END_PAGE + 1):
        # Wait until the loading popup is hidden before proceeding
        WebDriverWait(driver, 30).until(
            lambda d: d.find_element(By.ID, "ctl00_pnlPopupWait").value_of_css_property("display") == "none"
        )
        # Now wait for the table to be present
        table = WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.ID, "ctl00_B_Center_Lista_grdLista"))
        )

        # 5. Get all rows except the header, but skip the last row (which may have a different structure)
        rows = table.find_elements(By.XPATH, ".//tr[position()>1]")
        rows = rows[:-1] if len(rows) > 1 else rows

        for row in rows:
            cols = row.find_elements(By.TAG_NAME, "td")
            if len(cols) < 3:
                continue  # skip if not enough columns

            # 6. Extract required data
            col1_text = cols[0].text.strip()

            # Second column: get text from link and build hyperlink
            link_elem = cols[1].find_element(By.TAG_NAME, "a")
            col2_text = link_elem.text.strip()
            # Parse col2_text to extract firstString and secondString
            if "/" in col2_text:
                firstString, secondString = col2_text.split("/", 1)
                hyperlink = f"https://www.senat.ro/legis/lista.aspx?nr_cls={firstString}&an_cls={secondString}"
            else:
                hyperlink = ""

            # Third column: get <b> text from div with class
            div = cols[2].find_element(By.CLASS_NAME, "lista-legis-table-title-container")
            b_elem = div.find_element(By.TAG_NAME, "b")
            col3_text = b_elem.text.strip()

            # Fourth column: get text from the second div inside 'lista-legis-table-initiatori-container'
            initiatori_container = cols[2].find_element(By.CLASS_NAME, "lista-legis-table-initiatori-container")
            inner_divs = initiatori_container.find_elements(By.TAG_NAME, "div")
            if len(inner_divs) >= 2:
                initiatori_text = inner_divs[1].text.strip()
            else:
                initiatori_text = ""

            # Parse initiatori_text for known parties
            parties = ["PSD", "PNL", "USR", "UDMR", "AUR", "POT", "SOS", "minoritãti"]
            found_parties = [party for party in parties if party in initiatori_text]
            if found_parties:
                col4_text = ", ".join(found_parties)
            else:
                col4_text = initiatori_text

            data.append([col1_text, (col2_text, hyperlink), col3_text, col4_text])
            print(f"Page {page}: {hyperlink}")

        # Go to next page if not on the last page
        if page < END_PAGE:
            # Execute the JavaScript to go to the next page
            driver.execute_script(f"__doPostBack('ctl00$B_Center$Lista$grdLista','Page${page+1}')")
            time.sleep(1)  # Wait for the page to load

    # 7. Write to Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Senat Legislatie {SEARCH_YEAR}"
    ws.append(["Col1", "Col2", "Col3", "Col4"])

    # Set header bold
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for row in data:
        col1, (col2, link), col3, col4 = row
        ws.append([col1, col2, col3, col4])
        if link:
            ws.cell(row=ws.max_row, column=2).hyperlink = link
            ws.cell(row=ws.max_row, column=2).style = "Hyperlink"

    # Optional: set column widths for better readability
    ws.column_dimensions[get_column_letter(1)].width = 15
    ws.column_dimensions[get_column_letter(2)].width = 40
    ws.column_dimensions[get_column_letter(3)].width = 50
    ws.column_dimensions[get_column_letter(4)].width = 50

    wb.save(EXCEL_FILENAME)
    print(f"Excel file created: {EXCEL_FILENAME}")

finally:
    driver.quit()