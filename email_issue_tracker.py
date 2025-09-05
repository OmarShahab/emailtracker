import imaplib
import email
from email.header import decode_header
import os
import google.generativeai as genai
from datetime import datetime
from dotenv import load_dotenv
import json
from langchain_google_genai import ChatGoogleGenerativeAI
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.output_parsers import JsonOutputParser
from supabase import create_client, Client
from openpyxl import Workbook, load_workbook

# Load environment variables from .env file
load_dotenv()

EXCEL_FILE = "issue_tracker.xlsx"
EXCEL_COLUMNS = [
    "IssueID", "Summary", "Category", "Status", "From", "Date", "ThreadID", "History"
]

SUPABASE_URL = os.environ.get("SUPABASE_URL")
SUPABASE_KEY = os.environ.get("SUPABASE_KEY")
SUPABASE_TABLE = "issue_tracker"

def connect_supabase():
    if not SUPABASE_URL or not SUPABASE_KEY:
        raise Exception("Please set SUPABASE_URL and SUPABASE_KEY in your .env file.")
    return create_client(SUPABASE_URL, SUPABASE_KEY)

def connect_imap(server, email_user, app_password):
    print(f"Connecting to IMAP server: {server}")
    mail = imaplib.IMAP4_SSL(server)
    mail.login(email_user, app_password)
    mail.select("inbox")
    return mail

def fetch_unread_emails(mail):
    status, messages = mail.search(None, 'UNSEEN')
    email_ids = messages[0].split()
    print(f"Found {len(email_ids)} unread emails.")
    return email_ids

def parse_email(msg_bytes):
    msg = email.message_from_bytes(msg_bytes)
    subject, encoding = decode_header(msg.get("Subject"))[0]
    if isinstance(subject, bytes):
        subject = subject.decode(encoding or "utf-8", errors="ignore")
    sender = msg.get("From")
    date = msg.get("Date")
    message_id = msg.get("Message-ID")
    in_reply_to = msg.get("In-Reply-To")
    references = msg.get("References")

    # Extract plain text body
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = str(part.get("Content-Disposition"))
            if ctype == "text/plain" and "attachment" not in disp:
                charset = part.get_content_charset() or "utf-8"
                body = part.get_payload(decode=True).decode(charset, errors="ignore")
                break
    else:
        charset = msg.get_content_charset() or "utf-8"
        body = msg.get_payload(decode=True).decode(charset, errors="ignore")

    return {
        "subject": subject,
        "from": sender,
        "date": date,
        "body": body,
        "message_id": message_id,
        "in_reply_to": in_reply_to,
        "references": references
    }

def resolve_thread_id(email_data):
    """
    Use the earliest message in References if present and non-empty.
    Else use In-Reply-To.
    Else use this mail's own Message-ID.
    """
    if email_data["references"]:
        refs = email_data["references"].split()
        if refs:
            return refs[0]
    if email_data["in_reply_to"]:
        return email_data["in_reply_to"]
    return email_data["message_id"]

def setup_langchain_agent(api_key):
    llm = ChatGoogleGenerativeAI(model="gemini-2.5-flash", google_api_key=api_key)
    prompt = ChatPromptTemplate.from_messages([
        (
            "system",
            "You are an AI agent for issue tracking. "
            "Given the following email subject and body, summarize the issue in one sentence, "
            "categorize it into one of [Tech, Product, Finance, Ops, Strategy, Supply Chain, Other], "
            "and detect status [New, In Progress, Closed]. "
            "Return a JSON object with keys: summary, category, status."
        ),
        ("human", "Subject: {subject}\nBody: {body}")
    ])
    parser = JsonOutputParser()
    chain = prompt | llm | parser
    return chain

def analyze_issue(chain, subject, body):
    try:
        result = chain.invoke({"subject": subject, "body": body})
        # Ensure all required keys exist
        for key in ["summary", "category", "status"]:
            if key not in result:
                result[key] = ""
    except Exception as e:
        print("LangChain agent failed:", e)
        result = {"summary": "", "category": "Other", "status": "New"}
    return result

def excel_init():
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.append(EXCEL_COLUMNS)
        wb.save(EXCEL_FILE)

def excel_find_row(thread_id):
    excel_init()
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if row and len(row) > 6 and row[6] == thread_id:
            return wb, ws, idx
    return wb, ws, None

def excel_append_row(issue):
    excel_init()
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

def excel_update_row(thread_id, status, note):
    wb, ws, idx = excel_find_row(thread_id)
    if idx:
        status_col = EXCEL_COLUMNS.index("Status") + 1
        history_col = EXCEL_COLUMNS.index("History") + 1
        ws.cell(row=idx, column=status_col).value = status
        history_val = ws.cell(row=idx, column=history_col).value or ""
        ws.cell(row=idx, column=history_col).value = f"{history_val}\n{note}"
        wb.save(EXCEL_FILE)

def supabase_find_thread(supabase: Client, thread_id):
    result = supabase.table(SUPABASE_TABLE).select("*").eq("thread_id", thread_id).execute()
    if result.data:
        return result.data[0]
    return None

def supabase_insert_issue(supabase: Client, issue):
    payload = {
        "issue_id": issue.get("issue_id"),
        "summary": issue.get("summary"),
        "category": issue.get("category"),
        "status": issue.get("status"),
        "sender": issue.get("sender"),
        "date": issue.get("date"),
        "thread_id": issue.get("thread_id"),
        "history": issue.get("history"),
    }
    supabase.table(SUPABASE_TABLE).insert(payload).execute()

def supabase_update_issue(supabase: Client, thread_id, status, note):
    result = supabase.table(SUPABASE_TABLE).select("history").eq("thread_id", thread_id).execute()
    if result.data:
        history_val = result.data[0]["history"] or ""
        new_history = f"{history_val}\n{note}"
        supabase.table(SUPABASE_TABLE).update({"status": status, "history": new_history}).eq("thread_id", thread_id).execute()

def process_issue(supabase: Client, email_data, analysis, thread_id):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    note = f"{now}: {email_data['from']} - {email_data['subject']}"
    existing = supabase_find_thread(supabase, thread_id)
    if existing:
        supabase_update_issue(supabase, thread_id, analysis["status"], note)
        excel_update_row(thread_id, analysis["status"], note)
        print(f"Updated existing issue (ThreadID: {thread_id})")
    else:
        issue_id = f"ISSUE-{int(datetime.now().timestamp())}"
        new_issue = {
            "issue_id": issue_id,
            "summary": analysis["summary"],
            "category": analysis["category"],
            "status": analysis["status"],
            "sender": email_data["from"],
            "date": email_data["date"],
            "thread_id": thread_id,
            "history": note
        }
        supabase_insert_issue(supabase, new_issue)
        excel_append_row(new_issue)
        print(f"Created new issue (ThreadID: {thread_id})")

def main():
    IMAP_SERVER = os.environ.get("IMAP_SERVER", "imap.gmail.com")
    EMAIL_USER = os.environ.get("EMAIL_USER")
    APP_PASSWORD = os.environ.get("APP_PASSWORD")
    GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
    # --------------

    if not all([EMAIL_USER, APP_PASSWORD, GEMINI_API_KEY, SUPABASE_URL, SUPABASE_KEY]):
        print("Please set EMAIL_USER, APP_PASSWORD, GEMINI_API_KEY, SUPABASE_URL, SUPABASE_KEY in your .env file.")
        return

    mail = connect_imap(IMAP_SERVER, EMAIL_USER, APP_PASSWORD)
    email_ids = fetch_unread_emails(mail)
    langchain_chain = setup_langchain_agent(GEMINI_API_KEY)
    supabase = connect_supabase()

    for eid in email_ids:
        try:
            status, msg_data = mail.fetch(eid, "(RFC822)")
            if status != "OK":
                print(f"Failed to fetch email ID {eid}")
                continue
            email_data = parse_email(msg_data[0][1])
            print(f"Processing email: {email_data['subject']} From: {email_data['from']}")

            thread_id = resolve_thread_id(email_data)
            existing = supabase_find_thread(supabase, thread_id)

            if not existing:
                analysis = analyze_issue(langchain_chain, email_data["subject"], email_data["body"])
            else:
                analysis = analyze_issue(langchain_chain, "", email_data["body"])

            print(f"Gemini analysis: {analysis}")
            process_issue(supabase, email_data, analysis, thread_id)

            try:
                mail.store(eid, '+FLAGS', '\\Seen')
            except Exception as e:
                print(f"Could not mark email {eid} as seen: {e}")

        except Exception as e:
            print(f"Error processing email {eid}: {e}")

    print("Issue tracker updated.")

if __name__ == "__main__":
    main()
