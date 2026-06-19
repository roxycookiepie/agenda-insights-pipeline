import os
import re
import fitz  # PyMuPDF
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
SITE_PATH = (os.getenv("SHAREPOINT_SITE_PATH") or "").strip()
DRIVE_ID = os.getenv("DRIVE_ID")
AGENDA_DOCS_PARENT_ID = os.getenv("AGENDA_DOCS_PARENT_ID")

SQL_SERVER = os.getenv("SQL_SERVER")
SQL_DATABASE = os.getenv("SQL_DATABASE")
SQL_USERNAME = os.getenv("SQL_USERNAME")
SQL_PASSWORD = os.getenv("SQL_PASSWORD")

openai.api_type = "azure"
openai.api_version = "2024-02-01"
openai.api_base = os.getenv("AZURE_OPENAI_ENDPOINT")
openai.api_key = os.getenv("AZURE_OPENAI_KEY")
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT")

# -------------------- Load MC Links from SQL --------------------
def load_mc_links_from_sql():
    """Load M&C to Link mapping from SQL database instead of JSON file"""
    try:
        conn_str = (
            f"DRIVER={{ODBC Driver 17 for SQL Server}};"
            f"SERVER={SQL_SERVER};"
            f"DATABASE={SQL_DATABASE};"
            f"UID={SQL_USERNAME};"
            f"PWD={SQL_PASSWORD}"
        )
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()
        cursor.execute("SELECT MC, Link FROM dbo.AgendaInsights_FTW WHERE MC IS NOT NULL AND Link IS NOT NULL")
        rows = cursor.fetchall()
        conn.close()
        
        mc_links = {row[0]: row[1] for row in rows}
        print(f"✅ Loaded {len(mc_links)} M&C links from SQL database")
        return mc_links
    except Exception as e:
        print(f"⚠️ Warning: Could not load M&C links from SQL: {e}")
        return {}

MC_LINKS = load_mc_links_from_sql()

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

    mc = fields.get("mc")
    extracted_url = fields.get("url")
    
    # Normalize M&C format to ensure consistent matching
    if mc:
        # Remove extra spaces and normalize format
        mc_normalized = mc.replace(" ", "").upper()  # M&C25-0015
        mc = f"M&C {mc_normalized[3:]}" if mc_normalized.startswith("M&C") else mc
        fields["mc"] = mc
    
    # Priority: use extracted URL, then lookup in SQL database, else None
    if extracted_url:
        fields["link"] = extracted_url
        print(f"✓ Using extracted URL for {mc}")
    elif mc and mc in MC_LINKS:
        fields["link"] = MC_LINKS[mc]
        print(f"✓ Using URL from SQL database for {mc}")
    else:
        fields["link"] = None
        if mc:
            print(f"⚠️ No link found for {mc} (not in SQL database)")
            print(f"   Available keys sample: {list(MC_LINKS.keys())[:3]}")

    fields["city"] = "Fort Worth"
    
    # Remove the temporary 'url' field from fields dict
    fields.pop("url", None)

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
- URL/Link (extract any URLs or hyperlinks found in the document, or return null)

Respond in this JSON format ONLY — do not include any preamble or explanation:

{{
  "date": "YYYY-MM-DD",
  "cpn": "123456",
  "consultant": "Consultant Name",
  "amount": 123456.78,
  "project_name": "Project Title",
  "mc": "M&C 24-1234",
  "amendment": 0,
  "notes": null,
  "url": null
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

# -------------------- Database Update --------------------
def update_row_in_sql_server(agenda_file, fields):
    """
    Update existing M&C record with full extracted data.
    The record should already exist from step2.
    """
    conn_str = (
        f"DRIVER={{ODBC Driver 17 for SQL Server}};"
        f"SERVER={SQL_SERVER};"
        f"DATABASE={SQL_DATABASE};"
        f"UID={SQL_USERNAME};"
        f"PWD={SQL_PASSWORD}"
    )
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    mc = fields.get('mc')
    print(f"📝 Updating existing record for MC={mc}", flush=True)

    # Update the record with full data
    cursor.execute("""
        UPDATE dbo.AgendaInsights_FTW
        SET CPN = ?,
            Date = ?,
            Project_Name = ?,
            Consultant = ?,
            Amount = ?,
            Amendment = ?,
            Notes = ?,
            City = 'Fort Worth'
        WHERE MC = ?
    """, (
        fields["cpn"],
        fields["date"],
        fields["project_name"],
        fields["consultant"],
        fields["amount"],
        fields["amendment"],
        fields["notes"],
        mc
    ))

    if cursor.rowcount == 0:
        print(f"⚠️ No existing record found for {mc}, inserting new record", flush=True)
        # Fall back to INSERT if the record doesn't exist (shouldn't happen normally)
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
            fields.get("link"),
        ))

    conn.commit()
    conn.close()
    print(f"✅ Updated MC={mc} with City='Fort Worth'", flush=True)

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
        cursor.execute("SELECT MAX(Date) FROM dbo.AgendaInsights_FTW WHERE City = 'Fort Worth'")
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

                update_row_in_sql_server(file_name, fields)
                print(f"✅ Updated: {fields}")
            except Exception as e:
                print(f"❌ Error with {file_name}: {e}")

def run():
    """Entry point called by the pipeline."""
    process_sharepoint_agendas()
    print("\n🎉 Done extracting and inserting all M&C records.")

if __name__ == "__main__":
    run()
