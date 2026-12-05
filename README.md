# Dissertation Allocation Tool

Allocates students to dissertation projects: rank by Semester 1 average, then 1st, 2nd, 3rd choice within **project** capacity. Same rules as the Excel workbook on SharePoint.

## For staff (no IT knowledge needed)
Open the tool's web link, choose the filled-in workbook, click **Allocate**, download the result. The file never leaves your computer; the page runs in your browser.

## Files
- `index.html` - the web page (Python runs in the browser via Pyodide).
- `allocate.py` - the allocation logic. Also works from the command line: `python allocate.py input.xlsx output.xlsx`.
- `sample_input.xlsx` - synthetic demo data only.
- `test_allocate.py`, `reference_allocation.json` - tests; the reference is the result calculated by the Excel formulas. Run `pip install openpyxl pytest` then `pytest`.

## Put it online free with GitHub Pages
1. Create a GitHub account and a new **public** repository (e.g. `dissertation-allocator`).
2. Upload `index.html`, `allocate.py`, `README.md` and `sample_input.xlsx` (Add file > Upload files).
3. Settings > Pages > Source: **Deploy from a branch**, branch `main`, folder `/ (root)`, Save.
4. After a minute your link appears: `https://<your-username>.github.io/dissertation-allocator/`.
5. Open it, test with `sample_input.xlsx`, and compare with the Excel workbook result.

## Rules
- **Never commit real student data.** Only synthetic samples belong in the repository.
- Ties on average are ranked in the order they appear in the file and are not flagged here (the Excel workbook flags them).
- Students with a missing or non-numeric average are not ranked; they are listed on the Issues sheet.
- Before staff use it with real data, confirm with the University's data protection contact.
