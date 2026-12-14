"""Settings you may need to edit. Everything else lives in op_updater.py."""

# Everyone who can send an EOD. These are the names in the Agent column of the Data sheet and in the header of the
# month sheet (B5:J5); the dashboard counts rows by exactly these names (capitals do not matter).
AGENTS = [
    "Clifford Dionela", "Girlie Mae Ibañez", "Kaycelyn Ruidera", "Windy Anasarias", "Helen Patricia",
    "Karthik Kumar", "Gerald Gozar", "Varun", "Pankaj",
]

# Words people put in their EOD (the name column / the file name), lower-case -> the name used in the report
AGENT_ALIASES = {
    "clifford": "Clifford Dionela", "girlie": "Girlie Mae Ibañez", "girlie mae": "Girlie Mae Ibañez",
    "kaycelyn": "Kaycelyn Ruidera", "kc": "Kaycelyn Ruidera", "windy": "Windy Anasarias",
    "helen": "Helen Patricia", "karthik": "Karthik Kumar", "gerald": "Gerald Gozar", "varun": "Varun",
    "pankaj": "Pankaj",
}

DATA_SHEET = "Data"                 # raw-data sheet in the master
MONTH_SHEET_DATE_CELL = "B4"        # report-date cell on each month sheet (e.g. Dec'2026)

# Task names written to the Data sheet (spelling as used in the report; the dashboard ignores capitals)
TASK_TESTEQUITY = "TestEquity - Maintain order"
TASK_TEQUIPMENT = "Tequipment - Maintain Order"
TASK_HISCO = "Hisco - Maintain Order"
TASK_GUEST = "Guest Check Out"
PDF_TASKS = {                       # "Type of PO" in the PDF-orders EOD -> Task
    "purchase order": "PDF - Purchase Order",
    "revised po": "PDF - Revised PO",
    "approved o-hold": "Approved O-Hold",
    "approved o hold": "Approved O-Hold",
}

# The standard EOD (Contacts | Confirmation | Order# | PO terms | Note) may have a NOTE column. The report's "Note" column
# does not keep it today (only the PDF-orders EOD feeds it). Set to True to copy those notes into the Note column.
CARRY_STANDARD_NOTE = False
