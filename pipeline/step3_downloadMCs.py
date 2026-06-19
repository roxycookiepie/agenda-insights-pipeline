import os
import re
import requests
import pyodbc
from bs4 import BeautifulSoup
from urllib.parse import urljoin
from dotenv import load_dotenv
from msal import ConfidentialClientApplication

# -------------------- Load Configuration --------------------
load_dotenv()

BASE_URL = "https://fortworthgov.legistar.com/"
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

M_AND_C_PATTERN = re.compile(r"M&C\s*\d{2}-\d{4}", re.IGNORECASE)

# -------------------- SQL Utilities --------------------
def get_sql_connection():
    return pyodbc.connect(
        f"DRIVER={{ODBC Driver 17 for SQL Server}};"
        f"SERVER={SQL_SERVER};DATABASE={SQL_DATABASE};UID={SQL_USERNAME};PWD={SQL_PASSWORD}"
    )

# -------------------- Graph API --------------------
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
    return {item["name"]: item["id"] for item in resp.json()["value"] if item.get("folder")}

def upload_pdf_to_folder(token, drive_id, folder_id, filename, content_bytes):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{folder_id}:/{filename}:/content"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/pdf"
    }
    resp = requests.put(url, headers=headers, data=content_bytes)
    resp.raise_for_status()
    print(f"✅ Uploaded to SharePoint: {filename}")
    return resp.json()

def get_sharepoint_weburl(token, drive_id, item_id):
    """Get permanent SharePoint web URL from item ID (doesn't expire like download URLs)"""
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}"
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return resp.json().get("webUrl")

# -------------------- M&C Attachment Scraping --------------------
def download_mc_attachment(mc_label, mc_url):
    print(f"🔗 Visiting {mc_label} → {mc_url}")
    try:
        res = requests.get(mc_url)
        res.raise_for_status()
    except Exception as e:
        print(f"⚠️ Failed to access {mc_url}: {e}")
        return None, None

    soup = BeautifulSoup(res.text, "html.parser")
    attachments = soup.find("span", id="ctl00_ContentPlaceHolder1_lblAttachments2")
    if not attachments:
        print(f"❌ No attachments section found for {mc_label}")
        return None, None

    for link in attachments.find_all("a"):
        text = link.get_text(strip=True)
        href = link.get("href", "")
        if M_AND_C_PATTERN.search(text) and href:
            full_url = urljoin(BASE_URL, href)
            filename = f"{mc_label.upper()}.pdf"
            print(f"⬇️ Found attachment: {filename}")
            try:
                pdf = requests.get(full_url)
                pdf.raise_for_status()
                return filename, pdf.content
            except Exception as e:
                print(f"⚠️ Failed to download PDF: {e}")
                return None, None

    print(f"⚠️ No matching M&C attachment found in {mc_label}")
    return None, None

# -------------------- Entrypoint Function --------------------
def run():
    print("📎 Uploading M&C attachments to SharePoint...")
    token = get_graph_token()
    folder_map = list_child_folders(token, DRIVE_ID, AGENDA_DOCS_PARENT_ID)

    # Get MCs and their Legistar gateway links (should be populated by step2)
    conn = get_sql_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT MC, Link, Date FROM dbo.AgendaInsights_FTW WHERE Link LIKE '%legistar%' AND MC IS NOT NULL AND Date IS NOT NULL")
    rows = cursor.fetchall()
    conn.close()

    for mc, legistar_url, agenda_folder in rows:
        normalized_date = str(agenda_folder).strip().split()[0]
        folder_id = folder_map.get(normalized_date)
        if not folder_id:
            print(f"⚠️ No SharePoint folder found for date {agenda_folder} ({mc})")
            continue

        filename, file_bytes = download_mc_attachment(mc, legistar_url)
        if filename and file_bytes:
            try:
                uploaded_info = upload_pdf_to_folder(token, DRIVE_ID, folder_id, filename, file_bytes)
                item_id = uploaded_info.get("id")
                if item_id:
                    # Use webUrl (permanent) instead of downloadUrl (temporary auth token expires)
                    sharepoint_link = get_sharepoint_weburl(token, DRIVE_ID, item_id)
                    if sharepoint_link:
                        try:
                            conn = get_sql_connection()
                            cursor = conn.cursor()
                            cursor.execute("UPDATE dbo.AgendaInsights_FTW SET Link = ? WHERE MC = ?", (sharepoint_link, mc))
                            conn.commit()
                            conn.close()
                            print(f"✅ Updated SharePoint link in SQL for {mc}")
                        except Exception as e:
                            print(f"❌ Failed to update SQL for {mc}: {e}")
            except Exception as e:
                print(f"❌ Upload failed for {filename}: {e}")

    print("\n✅ All available M&C attachments processed.")
