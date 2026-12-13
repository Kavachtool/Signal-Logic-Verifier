# Signal logic verifier: Google Sheets Apps Script setup

1. Create a new Google Sheet (for example "Signal logic verifier").
2. Open **Extensions > Apps Script**.
3. Replace everything in `Code.gs` with the contents of `Code.gs` from this folder.
4. Click **+ > HTML**, name it `Index` (the editor adds `.html`), and paste in the contents of `Index.html`.
5. Click **Save**.
6. Click **Deploy > New deployment**, choose type **Web app**:
   - Execute as: **Me**
   - Who has access: **Only myself** (or your organisation, to share it)
7. Click **Deploy**, allow the permissions it asks for (it needs to edit this spreadsheet), and open the **Web app URL**.

You can also open it inside the sheet: reload the sheet and use the **Signal verifier > Open verifier** menu.

## Using it
- Load the TOC (.xls/.xlsx) as the logic sheet and the IXL relay log as the event data. Files are read in the browser and are not uploaded to Google.
- Click **Save results to Google Sheet** to write the `Problems` and `Routes` tabs and add one line to `Run history`.
- Relay naming rules are stored on the `Naming rules` tab, so each TOC's spreadsheet keeps its own rules.

## Updating
After you paste a new `Index.html` or `Code.gs`, use **Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy** so the web app URL serves the new code.

## Using a new TOC
- The control table is found by its headers (Entry Signal, Exit Signal, Requires Points, Requires Track Ckt Up in Route, Aspect of Entry Signal), not by column position, so the sheet can be anywhere in the workbook.
- After loading, open **Relays the app could not find**. Each line is a TOC condition with no matching relay in the log. Type the relay name (or click a suggestion), choose whether the condition is met when the relay is *picked up* or *dropped* (or *Ignore* if it is not a real condition), then press **Save and re-run**. Entries are kept per TOC on the `Manual relays` tab.
- Routes with skipped conditions are never shown as fault-free: their movements are counted as "not fully verified".

## Several stations and saved TOCs
- Choose several TOC files at once (one per station) and all IXL log files of all stations at once. Stations are taken from the log's Station column, or from the file names (e.g. `STN_IXL_0001` and `P00000_STN_TOC`).
- Use the Station buttons under the file boxes to switch between stations.
- Every TOC you load goes into the TOC library (the `Saved TOCs` tab inside Google Sheets, so it works on any device; browser storage on the web page). Next time load only the IXL logs: the saved TOC of each station in the log is picked automatically by its station code. Click a TOC in the library to leave it out or use it, × deletes it.
- "Relays that did not operate" lists signal aspects, points, tracks and LC gates from the TOC that never changed in the log; saving results also writes them to the `Relays not operated` tab.
