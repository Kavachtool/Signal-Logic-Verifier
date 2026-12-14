# Signal logic verifier

A web app for Kavach signalling data with two modules, picked at the top of the page:

1. **Signal logic verifier**: checks Kavach route logic against IXL relay event logs.
2. **Relay matcher**: fills in the railway relay name (from the DL report) for every Kavach relay in a template. Add the IXL log too and it also compares pickup and drop times, finds the railway relay by time when a name does not fit, and downloads a final .xlsx sheet.

## Signal logic verifier

- Load a Kavach TOC (.xls/.xlsx with a **Control Table** sheet) and one or more IXL relay logs (.xls/.xlsx/.csv).
- For every route it counts how often the logic was set and reports, with the input relay that was not proved and when it changed:
  - **SOC** (signal out of correspondence): loco movement over a route whose route set relay (RSR) was not picked up.
  - **Signal OFF, route not set**: signal taken OFF while a route condition was not proved.
  - Verified, Partly verified, Not verified, Logger gap, Suspected track failure and Incomplete run.
- Also shows: blank signals and points, relays that never operated, routes never used, blank log periods, calling-on routes separately, TIN conditions, and a From/To time filter.
- **Save all stations (Excel):** saves one .xlsx file for each station. Each file has a Summary sheet and one sheet for each section on screen (Problems, Calling-on, Why not set, Each route, Blank signals & points, Relays not found, Relays not operated, Each day).
- **TOC sections:** save the TOCs in use under a section name and keep as many sections as you like. When you load an IXL log, the section whose name is in the IXL file name (or that covers the most stations) is picked automatically, or pick one from the Section list.
- Works for any station. With no TOC it falls back to checking routes from the RSR relay names (tracks plus overlap only).

All files are read **inside your browser**. Nothing is uploaded, and no station data is stored in this repository. TOCs you add are saved only in your own browser (or in your own Google Sheet when you use the Apps Script version).

## Use it

- **On the web:** keep `index.html` and `app.js` in the same folder and open `index.html` in Chrome or Edge (works offline), or use the GitHub Pages link if it is turned on for this repository.
- **In Google Sheets:** follow [apps-script/SETUP.md](apps-script/SETUP.md).

## Files

| Path | What it is |
|---|---|
| `index.html` | The page: layout and styles (HTML + CSS) |
| `app.js` | All the JavaScript: file reading, route checks and screens |
| `apps-script/Code.gs`, `apps-script/Index.html` | Google Sheets Apps Script version (Index.html is the page and the JavaScript in one file, because Apps Script needs that) |
| `apps-script/SETUP.md` | How to install the Apps Script version |
| `src/` | Source: `head.html` (layout and styles), `core.js` (log reading), `xls.js` (Excel reader), `kavach.js` (route checks), `ui.js` (verifier screens), `rm.js` (relay matcher modules) |

## Changing the code

Edit the files in `src/`, then run `sh src/build.sh` (Mac, Linux or Git Bash on Windows). It rebuilds `index.html`, `app.js` and `apps-script/Index.html`. You can also edit `app.js` directly; then copy it between `<script>` and `</script>` in `apps-script/Index.html` to update the Apps Script version.

## Data safety

`.gitignore` blocks `.xls`, `.xlsx` and `.csv` files so TOCs and IXL logs are never committed by mistake. Do not add station files to this repository.
