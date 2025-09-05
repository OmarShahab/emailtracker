import os
from supabase import create_client, Client
from openpyxl import Workbook, load_workbook
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

SUPABASE_URL = os.getenv("SUPABASE_URL")
SUPABASE_KEY = os.getenv("SUPABASE_KEY")
EXCEL_FILE = "issue_tracker.xlsx"
HEADERS = ["IssueID", "Summary", "Category", "Status", "From", "Date", "ThreadID", "History"]

if not SUPABASE_URL or not SUPABASE_KEY:
    raise RuntimeError("Set SUPABASE_URL and SUPABASE_KEY in .env")

supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

# ---------- Excel helpers ----------
def ensure_excel_exists():
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "issues"
        ws.append(HEADERS)
        wb.save(EXCEL_FILE)

def append_issue_to_excel(issue):
    ensure_excel_exists()
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    row = [
        issue.get("issue_id"),
        issue.get("summary"),
        issue.get("category"),
        issue.get("status"),
        issue.get("sender"),
        issue.get("date"),
        issue.get("thread_id"),
        issue.get("history"),
    ]
    ws.append(row)
    wb.save(EXCEL_FILE)

def update_issue_in_excel(thread_id, status, new_note):
    ensure_excel_exists()
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    if "ThreadID" in headers:
        thread_col = headers.index("ThreadID") + 1
        status_col = headers.index("Status") + 1
        history_col = headers.index("History") + 1
    else:
        return False

    found = False
    for row in ws.iter_rows(min_row=2):
        if row and len(row) > thread_col - 1:
            cell_thread = row[thread_col - 1].value
            if cell_thread == thread_id:
                row[status_col - 1].value = status
                prev = row[history_col - 1].value or ""
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                row[history_col - 1].value = prev + ("\n" if prev else "") + f"{timestamp}: {new_note}"
                found = True
                break

    if found:
        wb.save(EXCEL_FILE)
    return found

# ---------- Supabase helpers ----------
def get_issue_by_thread(thread_id):
    res = supabase.table("issue_tracker").select("*").eq("thread_id", thread_id).execute()
    # res.data is a list of rows (or None)
    return res.data if res.data else []

def create_issue_in_db(issue):
    """
    issue: dict with keys issue_id, summary, category, status, sender, date, thread_id, history
    """
    payload = {
        "issue_id": issue.get("issue_id"),
        "summary": issue.get("summary"),
        "category": issue.get("category"),
        "status": issue.get("status"),
        "sender": issue.get("sender"),
        "date": issue.get("date"),        # ISO string or datetime
        "thread_id": issue.get("thread_id"),
        "history": issue.get("history"),
    }
    res = supabase.table("issue_tracker").insert(payload).execute()
    return res.data

def update_issue_status_history_in_db(thread_id, status, new_note):
    existing = get_issue_by_thread(thread_id)
    if not existing:
        return None
    row = existing[0]
    prev_history = row.get("history") or ""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    new_history = prev_history + ("\n" if prev_history else "") + f"{timestamp}: {new_note}"
    res = supabase.table("issue_tracker").update({
        "status": status,
        "history": new_history
    }).eq("thread_id", thread_id).execute()
    return res.data
    row = existing[0]
    prev_history = row.get("history") or ""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    new_history = prev_history + ("\n" if prev_history else "") + f"{timestamp}: {new_note}"
    res = supabase.table("issue_tracker").update({
        "status": status,
        "history": new_history
    }).eq("thread_id", thread_id).execute()
    return res.data
    return res.data
