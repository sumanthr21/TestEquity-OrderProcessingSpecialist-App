# Test Equity OS - Order Processing Specialist (E-Commerce Specialist) report updater

Upload the latest master report + each person's EOD workbook (up to 8-9 people), click **Update report**, download
the updated master. No more copy-paste by MIS.

## Daily routine
1. Open the app (your Streamlit link).
2. Upload yesterday's master `Test Equity - OS - Order Processing Specialist (E-Commerce Specialist) <date>.xlsx` and
   today's EOD of each person.
3. Confirm who sent each file (guessed from the name inside the EOD) and check the **report date** - the EODs have no
   date, so the app suggests the next working day after the master's current date; change it if needed.
4. Check the preview, click **Update report** (takes a few seconds), download, send to the Manager.

The app warns you if the master already has rows for that date.

## What the app changes in the master
* Appends one row per EOD line to the bottom of the **Data** sheet:
  Year, Month (e.g. `Dec'26`), Date, Week, Agent, Task, Contacts, Task1, Confirmation #, Order, PO Terms, Note,
  Comments/Email Subject.
* Sets the report date in **B4** of the month sheet (e.g. `Dec'2026`).
* Charts and formulas are untouched; Excel recalculates when the file is opened.

### Two EOD layouts are recognised automatically
| Layout | Columns | Used by |
|---|---|---|
| Standard | CONTACTS, CONFIRMATION/PO #, ORDER#, PO TERMS (+ NOTE), person's name (a header row is optional) | Varun, Karthik, Pankaj, Windy, Gerald |
| PDF orders | Contacts, TEQUIPMENT/HISCO/TestEquity, PO#, Email Subject, Order#, Type of PO, PO terms, Note | Girlie |

### Rules the app applies (the same ones your report already follows)
* **Task** (the EODs have none): PO terms starting `Guest` -> *Guest Check Out*; `Hisco-` -> *Hisco - Maintain Order*;
  `TE-` -> *Tequipment - Maintain Order*; otherwise contact `HISCO` -> Hisco, `TE ORDER` -> Tequipment, an e-mail
  address -> *TestEquity - Maintain order*. PDF orders: "Purchase order" -> *PDF - Purchase Order*,
  "Revised PO" -> *PDF - Revised PO*.
* **PO Terms:** `Net 30` -> `Net 30 Order`, `TE-Net 10` / `Hisco-Net 30` -> `Net 10 Order` / `Net 30 Order`,
  `Guest Order-CC` / `Credit Card` -> `CC Order`.
* **Order numbers** are stored as numbers (`4246928`), except with a suffix (`4247492-00`). Names are expanded to the
  names the dashboard counts (Gerald -> Gerald Gozar ...). Anything unrecognised is added as typed and flagged.

### Not carried (and why)
* **PDF orders, columns O-Q** (Transferred Email, Follow up Email, Additional Note): in your report these are filled
  by hand for some rows; they are not in Girlie's EOD, so they stay empty.
* **NOTE column of the standard EOD:** your report does not keep it (Gerald's 5 notes on 9-Dec are not in it). The app
  warns when a file has such notes. To copy them into the report's Note column set `CARRY_STANDARD_NOTE = True` in
  `config.py`.

## One-time setup
### 1. Put the code on GitHub (private repository)
```bash
cd order-processing-specialist-report-automation
git init
git add .
git commit -m "Order Processing Specialist report updater"
git branch -M main
git remote add origin https://github.com/<your-account>/order-processing-report.git
git push -u origin main
```
(Create the empty **private** repo on github.com first. `.gitignore` keeps every `.xlsx` out of Git.)

### 2. Deploy on Streamlit Community Cloud
1. Go to share.streamlit.io and sign in with GitHub.
2. **Create app** -> pick the repo, branch `main`, main file `app.py` -> **Deploy**.
3. App **Settings -> Secrets**: add `APP_PASSWORD = "choose-a-password"` (the app then asks for it).
4. App **Settings -> Sharing**: restrict viewing to your team's e-mail addresses.

Use a separate repo and a separate Streamlit app for each team - the apps share file names and must not be mixed.

### Run locally instead (optional)
```bash
pip install -r requirements.txt
streamlit run app.py
```

## When something changes
| Situation | What to do |
|---|---|
| New month | In the master, copy last month's sheet, rename it (e.g. `Jan'2027`) and update the month label cells (B1/B16) and the Daily/Weekly start dates as you do today. The app tells you if the month sheet is missing. |
| New person | Add the exact name to `AGENTS` and the first-name spelling to `AGENT_ALIASES` in `config.py`; the dashboard header (row 5) needs the same name. |
| New PO terms or EOD layout | The app warns about terms it does not know; adjust `map_terms` / `task_for_standard` in `op_updater.py` or send me the new file. |

## Good to know
* Keep using the **latest** master each day - the app adds to whatever you upload.
* The Data sheet has about 430,000 rows (250 MB of XML). The app copies it through in chunks: about 150 MB of memory
  and 5 seconds in my tests, so it fits Streamlit's free tier.
* New rows are stored as inline text (Excel converts them the next time you save). New e-mail addresses are not made
  into clickable links.
* Customer data never goes to GitHub; files are processed in memory only.

## Tested against your real files
The 296 rows of the 9-Dec update (six EODs) were rebuilt on a copy of the master with the 9-Dec rows removed. Every cell
matched your real report except the PDF columns O-Q above. The Dec'2026 daily table (296) and month-to-date table
(2,027) recomputed from the new rows equal the values saved in your report, cell for cell.
Unit tests: `python -m pytest tests`.
