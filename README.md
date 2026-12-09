# Malaria Parameter Database

Standardised malaria modelling parameters from sub-Saharan Africa research, compiled by MASHA students (University of Cape Town).

- **Website:** https://kamohelomosix.github.io/Malaria-parameter-database/ (or open `index.html` locally)
- **Data:** `data.csv` (all records, with review status) and `data.js` (same data, used by the website)
- **Search aliases:** `aliases.js` (extra words people might type for each parameter; see below)

## Load the data in R
```r
mpd <- read.csv("https://raw.githubusercontent.com/KamoheloMosix/Malaria-parameter-database/main/data.csv", check.names = FALSE)
subset(mpd, `Review status` == "OK" & `Sub-category` == "Vector control")
```

## Load the data in Python
```python
import pandas as pd
mpd = pd.read_csv("https://raw.githubusercontent.com/KamoheloMosix/Malaria-parameter-database/main/data.csv")
mpd[mpd["Review status"] == "OK"]
```

## Updating the data
1. In Google Sheets: File > Download > Microsoft Excel (.xlsx), and put the file in this folder.
2. Run `python update_site.py` (or double-click `update.bat` on Windows / `update.command` on Mac). Needs Python 3 and `pip install openpyxl`.
3. Upload the new `data.js` and `data.csv` to GitHub, or run `python update_site.py --push` if this folder is a cloned repo.

The script checks for duplicate IDs, spreadsheet errors, notes that start with "=", and parameters that still need search aliases. The site updates 1-2 minutes after the upload.

## Improving the search (aliases.js)
The search already ignores capital letters, extra spaces, underscores/hyphens, plurals and most typos.
`aliases.js` adds the *meaning* layer: for each standardised parameter it lists the other words people
might type (acronyms like EIP, symbols like mu_h, everyday phrases like "how long do mosquitoes live").

- To make a parameter easier to find, open `aliases.js`, find its line under `"concepts"` and add words to the list.
- If you add a NEW standardised parameter to the data, add a line for it in `aliases.js` too.
- `synonyms` = groups of words that mean the same thing; `spelling` = UK/US spellings and common misspellings.
- Keep the commas and quotation marks exactly as they are, otherwise the search will stop working.

## Reporting a mistake or a security problem
- Wrong or missing value in the data: open an Issue on this repository with the record ID (e.g. MP-0047) and what looks wrong.
- Security concern: see `SECURITY.md`.

## Licence and citation
To be confirmed by the MASHA supervisor before public launch (suggested: CC BY 4.0).
Each value originates from the cited source; please cite the original source for any value you use.
