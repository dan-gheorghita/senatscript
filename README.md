# senatScript.py

This Python script automates the extraction of legislative records from the Romanian Senate website (`senat.ro`) for a user-specified year. Using Selenium with Firefox, it:

1. **Loads the legislative list page** and selects the target year from a dropdown menu.
2. **Initiates a search** and iterates through pages 1 to 83 (configurable via `START_PAGE` and `END_PAGE`).
3. **On each page**, waits for a loading popup to disappear, then locates and iterates over table rows, extracting four fields per entry:
   - An identifier/number (`Col1`)
   - A title with a dynamically built hyperlink to the full legislative text (`Col2`)
   - The item's title/name (`Col3`)
   - The political parties of the initiators, with known party abbreviations (`PSD`, `PNL`, `USR`, `UDMR`, `AUR`, `POT`, `SOS`, `minoritãti`) normalized and joined, or raw text as fallback (`Col4`)
4. **Handles pagination** via JavaScript `__doPostBack` and brief waits for dynamic content to settle.
5. **Normalizes party names** by scanning initiator text against a known list, falling back to unparsed text if no match is found.
6. **Writes all collected data** into an Excel file (`openpyxl`) with:
   - A titled worksheet header (`["Col1", "Col2", "Col3", "Col4"]`)
   - Bold column headers
   - Embedded hyperlinks in column 2 where available
   - Adjusted column widths for readability
   - A filename based on the selected year: `senat_legislatie_{SEARCH_YEAR}.xlsx`

The script is designed for batch scraping of senatorial legislative activity, producing a structured, link-ready spreadsheet suitable for further analysis or reporting.