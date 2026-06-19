# pipeline/parse_agendas.py

import os
import requests
import fitz
import re
import json
import openai
from msal import ConfidentialClientApplication
from azure.storage.blob import BlobServiceClient
from dotenv import load_dotenv
import pyodbc

# -------------------- Load Configuration --------------------
load_dotenv()

TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
SITE_HOSTNAME = os.getenv("SHAREPOINT_SITE_HOSTNAME")
SITE_PATH = os.getenv("SHAREPOINT_SITE_PATH").strip()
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
print(f"🧠 Using OpenAI deployment: {AZURE_OPENAI_DEPLOYMENT}")

# -------------------- Regex Patterns --------------------
ITEM_SPLIT_PATTERN = re.compile(r"(?=\n?\d+\.\s)")
# Pattern to match M&C with number (handles whitespace/newlines between M&C and number)
MC_PATTERN = re.compile(r"M&C\s+(\d{2}-\d{4})", re.IGNORECASE)

# -------------------- Microsoft Graph --------------------
def get_graph_token():
    app = ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET
    )
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        raise Exception("❌ Could not get access token")
    return result["access_token"]

def list_child_folders(token, drive_id, parent_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{parent_id}/children"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return [item for item in response.json()["value"] if item.get("folder")]

def list_pdfs_in_folder(token, drive_id, folder_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{folder_id}/children"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return [item for item in response.json()["value"] if item["name"].endswith(".pdf")]

def download_pdf_bytes(token, drive_id, item_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.content

# -------------------- Parsing Helpers --------------------
def extract_text(pdf_bytes):
    with fitz.open("pdf", pdf_bytes) as doc:
        return "".join(page.get_text() for page in doc)

def extract_links(pdf_bytes):
    with fitz.open("pdf", pdf_bytes) as doc:
        links_map = {}
        for page in doc:
            links = page.get_links()
            words = page.get_text("words")
            for lnk in links:
                uri = lnk.get("uri")
                if not uri:
                    continue
                rect = fitz.Rect(lnk["from"])
                line_text = " ".join(w[4] for w in words if fitz.Rect(w[:4]).intersects(rect))
                match = MC_PATTERN.search(line_text)
                if match:
                    mc = f"M&C {match.group(1)}"
                    links_map[mc] = uri
        return links_map

def is_mc_relevant(item_text):
    try:
        # Log first 200 chars of item for debugging
        preview = item_text[:200].replace('\n', ' ')
        print(f"🤖 Calling OpenAI to check relevance for: {preview}...", flush=True)
        response = openai.ChatCompletion.create(
            engine=AZURE_OPENAI_DEPLOYMENT,
            messages=[
                {
                    "role": "system",
                    "content": (
                        "You are an assistant that reviews city council agenda items for a civil engineering company. "
                        "Mark an item as relevant if it is civil engineering related. "
                        "Include civil engineering agreements, amendments, design, planning, transportation, water, "
                        "wastewater, stormwater, utility, and public works engineering projects. "
                        "Exclude items not related to civil engineering. "
                        "Respond only with 'Yes' or 'No'."
                    )
                },
                {
                    "role": "user",
                    "content": item_text
                }
            ],
            temperature=0,
            max_completion_tokens=500,
            timeout=30  # Add 30s timeout to prevent hanging
        )
        result = response["choices"][0]["message"]["content"].strip().lower()
        print(f"✅ OpenAI response: {result}", flush=True)
        return "yes" in result
    except Exception as e:
        print(f"⚠️ GPT relevance error: {type(e).__name__}: {e}", flush=True)
        import traceback
        traceback.print_exc()
        return False

def extract_mc_items(text):
    items = ITEM_SPLIT_PATTERN.split(text.replace("\r", ""))
    relevant = []
    
    print(f"   DEBUG: Total text length: {len(text)} chars", flush=True)
    print(f"   DEBUG: First 500 chars of text: {text[:500]}", flush=True)
    print(f"   DEBUG: Found {len(items)} numbered items to check", flush=True)
    
    # Show all items for debugging
    for i, item in enumerate(items[:10]):  # Show first 10 items
        preview = item.strip()[:150].replace('\n', '\\n').replace('\t', '\\t')
        print(f"   DEBUG item {i} preview: {preview}", flush=True)

    for i, item in enumerate(items):
        item_clean = item.strip()
        if not item_clean:
            continue
        
        # Debug: Show first 200 chars of each item that might contain M&C
        if "M&C" in item_clean.upper() or "M & C" in item_clean.upper():
            preview = item_clean[:200].replace('\n', '\\n').replace('\t', '\\t')
            print(f"   DEBUG M&C item {i}: {preview}...", flush=True)
            print(f"   DEBUG: Testing pattern '{MC_PATTERN.pattern}' against item", flush=True)
        
        match = MC_PATTERN.search(item_clean)
        if not match:
            if "M&C" in item_clean.upper() or "M & C" in item_clean.upper():
                print(f"   DEBUG: No regex match found for item {i}", flush=True)
            continue
        mc_number = f"M&C {match.group(1)}"
        print(f"   Found candidate: {mc_number}", flush=True)
        if is_mc_relevant(item_clean):
            relevant.append(mc_number)
            print(f"   ✅ ACCEPTED: {mc_number}", flush=True)
        else:
            print(f"   ❌ REJECTED: {mc_number}", flush=True)

    return relevant

def parse_agenda(pdf_bytes):
    text = extract_text(pdf_bytes)
    mcs = extract_mc_items(text)
    links = extract_links(pdf_bytes)
    return [{"mc": mc, "url": links.get(mc)} for mc in mcs]

def insert_mc_stub_to_sql(mc, url, agenda_folder):
    """
    Inserts an M&C stub into the SQL table with the link and agenda date (stored as text).

    Parameters:
        mc (str): M&C number (e.g. "M&C 25-1234")
        url (str or None): Legistar URL if available
        agenda_folder (str): The SharePoint folder name, which is also the agenda date (e.g. "2025-04-22")
    """
    conn_str = (
        f"DRIVER={{ODBC Driver 17 for SQL Server}};"
        f"SERVER={SQL_SERVER};DATABASE={SQL_DATABASE};UID={SQL_USERNAME};PWD={SQL_PASSWORD}"
    )
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    # Avoid duplicates
    cursor.execute("SELECT COUNT(*) FROM dbo.AgendaInsights_FTW WHERE MC = ?", mc)
    if cursor.fetchone()[0] == 0:
        cursor.execute("""
            INSERT INTO dbo.AgendaInsights_FTW (MC, Link, Date)
            VALUES (?, ?, ?)
        """, (mc, url, agenda_folder))  # Date stored as text
        conn.commit()

    conn.close()


# -------------------- Entrypoint Function --------------------
def run():
    print("🚀 Parsing agendas to extract relevant M&C items...", flush=True)
    try:
        print("🔐 Getting Graph token...", flush=True)
        token = get_graph_token()
        print("📂 Listing agenda folders...", flush=True)
        folders = list_child_folders(token, DRIVE_ID, AGENDA_DOCS_PARENT_ID)
        print(f"📁 Found {len(folders)} agenda date folders.", flush=True)

        for i, folder in enumerate(folders):
            folder_name = folder["name"]
            folder_id = folder["id"]
            print(f"\n[{i+1}/{len(folders)}] 📁 {folder_name}", flush=True)
            
            try:
                pdfs = list_pdfs_in_folder(token, DRIVE_ID, folder_id)
                if not pdfs:
                    print(f"  ⚠️ No PDFs in {folder_name}", flush=True)
                    continue

                print(f"  📄 Found {len(pdfs)} PDF(s) in folder", flush=True)
                
                for pdf_idx, pdf_file in enumerate(pdfs, 1):
                    print(f"  📄 Processing [{pdf_idx}/{len(pdfs)}] {pdf_file['name']}", flush=True)
                    
                    print(f"  ⬇️ Downloading PDF...", flush=True)
                    pdf_bytes = download_pdf_bytes(token, DRIVE_ID, pdf_file["id"])
                    print(f"  📝 Extracting text and analyzing...", flush=True)
                    results = parse_agenda(pdf_bytes)

                    if results:
                        print(f"  ✅ Found {len(results)} relevant M&C items", flush=True)
                        for item in results:
                            mc = item["mc"]
                            url = item["url"]
                            insert_mc_stub_to_sql(mc, url, folder_name)
                            print(f"    - {mc} → {url or 'No link'}", flush=True)
                    else:
                        print("  ⚠️ No relevant M&C items found.", flush=True)
            except Exception as e:
                print(f"  ❌ Failed to process {folder_name}: {type(e).__name__}: {e}", flush=True)
                import traceback
                traceback.print_exc()
                continue

        print("\n✅ Agenda parsing complete. All M&C stubs inserted to SQL.", flush=True)
    except Exception as e:
        print(f"\n❌ Step2 failed: {type(e).__name__}: {e}", flush=True)
        import traceback
        traceback.print_exc()
        raise

