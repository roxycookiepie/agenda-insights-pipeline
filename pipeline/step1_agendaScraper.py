# pipeline/agenda_scraper.py  (or pipeline/step1_agendaScraper.py)

import os
import time
import requests
from bs4 import BeautifulSoup
from datetime import datetime
from urllib.parse import urljoin
from msal import ConfidentialClientApplication
from dotenv import load_dotenv
from urllib.parse import quote  # kept from your code even if unused
import json

# Load environment variables
load_dotenv()

# --- Config ---
TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
SITE_HOSTNAME = os.getenv("SHAREPOINT_SITE_HOSTNAME")
SITE_PATH = (os.getenv("SHAREPOINT_SITE_PATH") or "").strip()
FOLDER_ROOT = os.getenv("SHAREPOINT_FOLDER_PATH")
drive_id = os.getenv("DRIVE_ID")
parent_id = os.getenv("AGENDA_DOCS_PARENT_ID")

BASE_URL = "https://fortworthgov.legistar.com/Calendar.aspx"

def get_agenda_links():
    """Scrape agenda links using requests + BeautifulSoup (server-rendered content)"""
    print("🧭 Fetching Fort Worth calendar page...")
    
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
    }
    response = requests.get(BASE_URL, headers=headers)
    response.raise_for_status()
    
    soup = BeautifulSoup(response.text, "html.parser")
    rows = soup.find_all("tr", class_=["rgRow", "rgAltRow"])

    links = []
    for row in rows:
        cells = row.find_all("td")
        if len(cells) < 2:
            continue
        name_text = cells[0].get_text(strip=True).upper()
        date_text = cells[1].get_text(strip=True)

        if "CITY COUNCIL" in name_text and "WORKSESSION" not in name_text and "PUBLIC COMMENT" not in name_text:
            try:
                date = datetime.strptime(date_text, "%m/%d/%Y").date()
            except ValueError:
                continue
            agenda_link_tag = row.find("a", href=lambda h: h and "View.ashx?M=A&ID=" in h)
            if agenda_link_tag:
                full_url = urljoin(BASE_URL, agenda_link_tag['href'])
                links.append((full_url, date))
            else:
                print(f"⚠️ No agenda for {date_text} — {name_text}")
    
    print(f"✅ Found {len(links)} council meeting agendas")
    return links

def get_graph_token(scope=["https://graph.microsoft.com/.default"]):
    print("🔐 Getting Microsoft Graph API access token")
    app = ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET
    )
    result = app.acquire_token_for_client(scopes=scope)
    if "access_token" in result:
        return result["access_token"]
    else:
        raise Exception(f"❌ Could not obtain access token: {result.get('error_description', result)}")

def get_site_id(token):
    url = f"https://graph.microsoft.com/v1.0/sites/{SITE_HOSTNAME}:/{SITE_PATH}"
    resp = requests.get(url, headers={"Authorization": f"Bearer {token}"})
    resp.raise_for_status()
    return resp.json()["id"]

def upload_to_sharepoint(token, drive_id, parent_id, filename, content_bytes, max_retries=3):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{parent_id}:/{filename}:/content"
    headers = {
        'Authorization': f'Bearer {token}',
        'Content-Type': 'application/pdf'
    }

    for attempt in range(1, max_retries + 1):
        try:
            response = requests.put(url, headers=headers, data=content_bytes)
            response.raise_for_status()
            print(f"✅ Uploaded: {filename}")
            return response
        except requests.exceptions.HTTPError as e:
            if e.response.status_code == 423:
                print(f"⏳ Locked error (attempt {attempt}) for {filename}, retrying in 3s...")
                time.sleep(3)
            else:
                raise
    raise Exception(f"❌ Failed after {max_retries} retries: {filename}")

def ensure_date_folder_exists(token, drive_id, date_folder_name):
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    create_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{parent_id}/children"
    payload = {
        "name": date_folder_name,
        "folder": {},
        "@microsoft.graph.conflictBehavior": "replace"
    }
    response = requests.post(create_url, headers=headers, json=payload)
    response.raise_for_status()
    folder_id = response.json()["id"]
    print(f"📁 Ensured folder: {date_folder_name}")
    return folder_id

def download_and_upload_agenda(token, site_id, url, date_obj, counter=1):
    date_str = date_obj.isoformat()
    # Add counter suffix if there are multiple meetings on same date
    if counter > 1:
        filename = f"{date_str}_agenda_{counter}.pdf"
    else:
        filename = f"{date_str}_agenda.pdf"
    folder_id = ensure_date_folder_exists(token, drive_id, date_str)
    print(f"⬇️ Downloading: {filename}")
    with requests.get(url, stream=True) as r:
        r.raise_for_status()
        content_bytes = r.content
    upload_to_sharepoint(token, drive_id, folder_id, filename, content_bytes)

# ------------------ Main Entry (unchanged) ------------------

def run():
    print("🚀 Starting agenda scrape and upload")
    links = get_agenda_links()
    print(f"🔍 Found {len(links)} agendas")

    token = get_graph_token()
    site_id = get_site_id(token)

    # Track how many meetings per date to create unique filenames
    date_counters = {}
    
    for url, date in links:
        try:
            # Increment counter for this date
            date_str = date.isoformat()
            date_counters[date_str] = date_counters.get(date_str, 0) + 1
            counter = date_counters[date_str]
            
            download_and_upload_agenda(token, site_id, url, date, counter)
        except Exception as e:
            print(f"❌ Error processing {date}: {e}")
