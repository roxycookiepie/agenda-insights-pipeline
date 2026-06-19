import os
import re
import fitz  # PyMuPDF
import sqlite3
import requests
from datetime import datetime
from dotenv import load_dotenv
from msal import ConfidentialClientApplication
import json
import pyodbc
import openai

# -------------------- Load Configuration --------------------
load_dotenv()

TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
SITE_HOSTNAME = os.getenv("SHAREPOINT_SITE_HOSTNAME")
SITE_PATH = os.getenv("SHAREPOINT_SITE_PATH").strip()
DRIVE_ID = "${SHAREPOINT_DRIVE_ID}"
AGENDA_DOCS_PARENT_ID = "${SHAREPOINT_FOLDER_ID}"  # Points to AgendaDocs

SQL_SERVER = os.getenv("SQL_SERVER")     # e.g., 'localhost\\SQLEXPRESS'
SQL_DATABASE = os.getenv("SQL_DATABASE") # e.g., 'MyDB'
SQL_USERNAME = os.getenv("SQL_USERNAME")
SQL_PASSWORD = os.getenv("SQL_PASSWORD")

openai.api_type = "azure"
openai.api_version = "2024-02-01"
openai.api_base = os.getenv("AZURE_OPENAI_ENDPOINT")
openai.api_key = os.getenv("AZURE_OPENAI_KEY")
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT")
print(f"Using OpenAI deployment: {AZURE_OPENAI_DEPLOYMENT}")

MC_LINKS_FILE = "mc_links.json"

try:
    with open(MC_LINKS_FILE, "r") as f:
        MC_LINKS = json.load(f)
except FileNotFoundError:
    print(f"⚠️ Warning: {MC_LINKS_FILE} not found. M&C links will not be inserted.")
    MC_LINKS = {}

# -------------------- Regex Patterns --------------------
DATE_PATTERN = re.compile(r"DATE:\s*(\d{2}/\d{2}/\d{2})")
CPN_PATTERN = re.compile(r"City Project No\.\s*(\d+)")
CONSULTANT_PATTERN = re.compile(
    r"with ([\w\s,&.\–—\-]+?(?:Inc|LLC|Ltd|Engineers|LP|PLLC|Corporation|Company))",
    re.IGNORECASE
)
AMOUNT_PATTERN = re.compile(r"\$(\d[\d,]*\.\d{2})")
PROJECT_NAME_PATTERN = re.compile(
    r"for\s+(?!the\s+purpose\s+of\s+funding\s+)(?:the\s+)?([A-Z][^:]{5,150}?)\s+(?:project|Project)\b",
    re.IGNORECASE
)
M_C_PATTERN = re.compile(r"M&C FILE NUMBER:\s*(M&C\s*\d{2}-\d{4})", re.IGNORECASE)
AMENDMENT_PATTERN = re.compile(r"Amendment (?:No\.?|Number)\s*(\d+)", re.IGNORECASE)

# -------------------- SQLite Setup --------------------
DB_PATH = "agendas.db"
conn = sqlite3.connect(DB_PATH)
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS agenda_projects (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    agenda_file TEXT,
    date TEXT,
    cpn TEXT,
    project_name TEXT,
    consultant TEXT,
    amount REAL
)
""")
conn.commit()

# -------------------- Graph API Auth --------------------
def get_graph_token():
    app = ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET
    )
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        raise Exception("❌ Failed to get access token")
    return result["access_token"]

def list_child_folders(token, drive_id, parent_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{parent_id}/children"
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return [item for item in resp.json()["value"] if item.get("folder")]

def list_mc_pdfs_in_folder(token, drive_id, folder_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{folder_id}/children"
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return [
        item for item in resp.json()["value"]
        if item["name"].endswith(".pdf") and item["name"].startswith("M&C ")
    ]

def download_pdf_bytes(token, drive_id, item_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return resp.content

# -------------------- Extraction Logic --------------------
def extract_fields_from_pdf_bytes(pdf_bytes):
    with fitz.open("pdf", pdf_bytes) as doc:
        text = "\n".join(page.get_text() for page in doc)
        text = " ".join(text.split())

    fields = extract_fields_with_gpt(text)
    if not fields:
        raise ValueError("❌ Failed to extract fields from GPT.")

    # Attach SharePoint link if known
    mc = fields.get("mc")
    if mc and mc in MC_LINKS:
        fields["link"] = MC_LINKS[mc]
    else:
        fields["link"] = None

    # ✅ Ensure City exists in memory (for clarity in logs)
    fields["city"] = "Fort Worth"

    return fields

def extract_fields_with_gpt(text):
    prompt = f"""
You are a helpful assistant that extracts structured data from city council M&C documents. 
Please extract the following fields from the agenda text below:

- Date (in format YYYY-MM-DD)
- City Project Number (CPN)
- Consultant
- Amount (as a number)
- Project Name
- M&C Number (like M&C 24-1234)
- Amendment Number (if mentioned, otherwise return 0)

Respond in this JSON format ONLY — do not include any preamble or explanation:

{{
  "date": "YYYY-MM-DD",
  "cpn": "123456",
  "consultant": "Consultant Name",
  "amount": 123456.78,
  "project_name": "Project Title",
  "mc": "M&C 24-1234",
  "amendment": 0,
  "notes": null
}}

Here is the agenda text:

\"\"\" 
{text}
\"\"\" 
"""
    try:
        response = openai.ChatCompletion.create(
            engine=AZURE_OPENAI_DEPLOYMENT,
            messages=[
                {"role": "system", "content": "You are a data extraction assistant."},
                {"role": "user", "content": prompt}
            ],
            temperature=0,
            max_completion_tokens=800
        )
        content = response["choices"][0]["message"]["content"].strip()

        # Remove Markdown code fencing if present
        if content.startswith("```json"):
            content = content.removeprefix("```json").strip()
        if content.endswith("```"):
            content = content.removesuffix("```").strip()

        print(f"\n🔎 GPT Cleaned Response:\n{content}\n")

        return json.loads(content)
    except json.JSONDecodeError as je:
        print(f"⚠️ GPT returned non-JSON output. Check formatting. Error: {je}")
        return None
    except Exception as e:
        print(f"⚠️ GPT extraction error: {e}")
        return None

# -------------------- Database Insertion --------------------
def insert_row(agenda_file, fields):
    # (kept for parity; uses the same shape—City hardcoded to 'Fort Worth')
    print(f"📝 About to insert (SQLite helper) MC={fields.get('mc')} City={fields.get('city')}", flush=True)
    cursor.execute("""
        INSERT INTO dbo.AgendaInsights_FTW
            (CPN, Category, Date, Project_Name, Consultant, Amount, MC, Amendment, Notes, Link, City)
        VALUES
            (?,   '',       ?,    ?,           ?,          ?,      ?,  ?,         ?,    ?,    'Fort Worth')
    """, (
        fields["cpn"],
        fields["date"],
        fields["project_name"],
        fields["consultant"],
        fields["amount"],
        fields["mc"],
        fields["amendment"],
        fields["notes"],
        fields["link"],
    ))

def insert_row_to_sql_server(agenda_file, fields):
    conn_str = (
        f"DRIVER={{ODBC Driver 17 for SQL Server}};"
        f"SERVER={SQL_SERVER};"
        f"DATABASE={SQL_DATABASE};"
        f"UID={SQL_USERNAME};"
        f"PWD={SQL_PASSWORD}"
    )
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    print(f"📝 About to insert (SQL Server) MC={fields.get('mc')} City={fields.get('city')}", flush=True)

    # City is hardcoded as a SQL literal => guarantees 'Fort Worth' on every insert
    cursor.execute("""
        INSERT INTO dbo.AgendaInsights_FTW
            (CPN, Category, Date, Project_Name, Consultant, Amount, MC, Amendment, Notes, Link, City)
        VALUES
            (?,   '',       ?,    ?,           ?,          ?,      ?,  ?,         ?,    ?,    'Fort Worth')
    """, (
        fields["cpn"],
        fields["date"],
        fields["project_name"],
        fields["consultant"],
        fields["amount"],
        fields["mc"],
        fields["amendment"],
        fields["notes"],
        fields["link"],
    ))

    conn.commit()
    conn.close()
    print(f"✅ Inserted MC={fields.get('mc')} with City='Fort Worth'", flush=True)

def get_latest_sql_date():
    conn_str = (
        f"DRIVER={{ODBC Driver 17 for SQL Server}};"
        f"SERVER={SQL_SERVER};"
        f"DATABASE={SQL_DATABASE};"
        f"UID={SQL_USERNAME};"
        f"PWD={SQL_PASSWORD}"
    )
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    try:
        cursor.execute("SELECT MAX(Date) FROM dbo.AgendaInsights_FTW")
        result = cursor.fetchone()
        conn.close()
        if result and result[0]:
            return result[0].date() if isinstance(result[0], datetime) else result[0]
    except Exception as e:
        print(f"⚠️ Could not fetch latest SQL date: {e}")
    return None

# -------------------- Main Loop --------------------
def process_sharepoint_agendas():
    token = get_graph_token()
    folders = list_child_folders(token, DRIVE_ID, AGENDA_DOCS_PARENT_ID)
    print(f"\n📁 Found {len(folders)} folders in AgendaDocs")

    latest_date = get_latest_sql_date()
    if latest_date:
        print(f"🗓️ Latest record in SQL Server is dated: {latest_date}")
    else:
        print("🆕 No existing records in SQL Server")

    for folder in folders:
        folder_name = folder["name"]
        folder_id = folder["id"]
        mc_pdfs = list_mc_pdfs_in_folder(token, DRIVE_ID, folder_id)
        if not mc_pdfs:
            print(f"⚠️ No MC PDFs in {folder_name}")
            continue

        for pdf in mc_pdfs:
            file_name = pdf["name"]
            print(f"🔍 Processing {folder_name}/{file_name}")
            try:
                pdf_bytes = download_pdf_bytes(token, DRIVE_ID, pdf["id"])
                fields = extract_fields_from_pdf_bytes(pdf_bytes)
                record_date = datetime.strptime(fields["date"], "%Y-%m-%d").date()

                if latest_date and record_date <= latest_date:
                    print(f"⏩ Skipping {file_name}: date {record_date} is not newer than {latest_date}")
                    continue

                insert_row_to_sql_server(file_name, fields)
                print(f"✅ Inserted: {fields}")
            except Exception as e:
                print(f"❌ Error with {file_name}: {e}")

if __name__ == "__main__":
    process_sharepoint_agendas()
    print("\n🎉 Done extracting and inserting all records into agendas.db")
