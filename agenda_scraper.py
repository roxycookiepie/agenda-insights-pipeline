import os
import requests
from bs4 import BeautifulSoup
from datetime import datetime
from urllib.parse import urljoin
from msal import ConfidentialClientApplication
from dotenv import load_dotenv
from urllib.parse import quote
import json
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service as ChromeService
import time

load_dotenv()

# --- SharePoint & Graph Config ---
TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
SITE_HOSTNAME = os.getenv("SHAREPOINT_SITE_HOSTNAME")            
SITE_PATH = os.getenv("SHAREPOINT_SITE_PATH").strip()                  
FOLDER_ROOT = os.getenv("SHAREPOINT_FOLDER_PATH") 
drive_id = "${SHAREPOINT_DRIVE_ID}"
parent_id = "${SHAREPOINT_FOLDER_ID}"

BASE_URL = "https://fortworthgov.legistar.com/Calendar.aspx"

# ------------------ Graph Auth ------------------
def get_graph_token(scope=["https://graph.microsoft.com/.default"]):
    """Get Microsoft Graph API access token with better configuration management"""
    print("🔐 Getting Microsoft Graph API access token")
    tenant_id = TENANT_ID
    client_id = CLIENT_ID
    client_secret = CLIENT_SECRET
    if not all([tenant_id, client_id, client_secret]):
        print("❌ Missing Microsoft Graph API credentials in config")
        raise ValueError("Missing Microsoft Graph API credentials in config")
    try:
        app = ConfidentialClientApplication(
            client_id,
            authority=f"https://login.microsoftonline.com/{tenant_id}",
            client_credential=client_secret
        )
        result = app.acquire_token_for_client(scopes=scope)
        if "access_token" in result:
            token = result["access_token"]
            print("✅ Successfully obtained access token")
            return token
        else:
            error_msg = f"❌ Could not obtain access token: {result.get('error_description', result)}"
            print(error_msg)
            raise Exception(error_msg)
    except Exception as e:
        print(f"❌ Failed to get access token: {str(e)}")
        raise
 

# ------------------ SharePoint Upload ------------------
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
                raise  # re-raise other errors immediately
    raise Exception(f"❌ Failed after {max_retries} retries due to persistent lock: {filename}")


 

# ------------------ Agenda Scraping ------------------
def get_agenda_links():
    print("🧭 Launching Selenium browser to load agenda list...")
    options = Options()
    options.add_argument("--headless")  # run in background
    options.add_argument("--disable-gpu")
    driver = webdriver.Chrome(service=ChromeService(), options=options)

    try:
        driver.get(BASE_URL)
        time.sleep(3)  # Wait for JS to render

        soup = BeautifulSoup(driver.page_source, "html.parser")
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
                    print(f"⚠️ No agenda available for {date_text} — {name_text}")
        return links

    finally:
        driver.quit()

def ensure_date_folder_exists(token, drive_id, date_folder_name):
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }

    # Create the folder inside known parent (AgendaDocs)
    create_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{parent_id}/children"
    payload = {
        "name": date_folder_name,
        "folder": {},
        "@microsoft.graph.conflictBehavior": "replace"
    }
    response = requests.post(create_url, headers=headers, json=payload)
    response.raise_for_status()

    folder_id = response.json()["id"]
    print(f"📁 Ensured date folder: {date_folder_name}")
    return folder_id



def download_and_upload_agenda(token, site_id, url, date_obj):
    date_str = date_obj.isoformat()
    filename = f"{date_str}_agenda.pdf"

    # Only create date folder inside AgendaDocs
    print("📁 Ensuring date folder")
    folder_id = ensure_date_folder_exists(token, drive_id, date_str)

    print(f"⬇️ Downloading: {filename}...")
    with requests.get(url, stream=True) as r:
        r.raise_for_status()
        content_bytes = r.content

    upload_to_sharepoint(token, drive_id, folder_id, filename, content_bytes)


# ------------------ Orchestrator ------------------
def scrape_and_upload_agendas():
    print("Starting agenda scrape...")
    links = get_agenda_links()
    print(f"Found {len(links)} agendas")

    token = get_graph_token()
    site_id = get_site_id(token)

    for url, date in links:
        try:
            download_and_upload_agenda(token, site_id, url, date)
        except Exception as e:
            print(f"❌ Failed for {date}: {e}")

if __name__ == "__main__":
    scrape_and_upload_agendas()
