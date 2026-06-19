import os
import re
import json
import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin
from dotenv import load_dotenv
from msal import ConfidentialClientApplication

# -------------------- CONFIG --------------------
load_dotenv()

BASE_URL = "https://fortworthgov.legistar.com/"
RESULTS_JSON = "parsed_results.json"

TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
SITE_HOSTNAME = os.getenv("SHAREPOINT_SITE_HOSTNAME")
SITE_PATH = os.getenv("SHAREPOINT_SITE_PATH").strip()
DRIVE_ID = "${SHAREPOINT_DRIVE_ID}"
AGENDA_DOCS_PARENT_ID = "${SHAREPOINT_FOLDER_ID}"

M_AND_C_PATTERN = re.compile(r"M&C\s*\d{2}-\d{4}", re.IGNORECASE)
MC_LINKS_JSON = "mc_links.json"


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

# -------------------- M&C Attachment Parsing --------------------
def download_mc_attachment(mc_label, mc_url):
    """Scrape the M&C webpage to find the first PDF link with an M&C label."""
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

# -------------------- Main Runner --------------------
def main():
    token = get_graph_token()
    folder_map = list_child_folders(token, DRIVE_ID, AGENDA_DOCS_PARENT_ID)

    with open(RESULTS_JSON, "r") as f:
        parsed_data = json.load(f)

    mc_link_map = {}

    for agenda_filename, items in parsed_data.items():
        # Find matching SharePoint folder based on agenda filename
        folder_key = agenda_filename.replace("_agenda.pdf", "")
        if folder_key not in folder_map:
            print(f"⚠️ No SharePoint folder found for {folder_key}")
            continue
        folder_id = folder_map[folder_key]

        for item in items:
            mc = item.get("mc")
            url = item.get("url")
            if not mc or not url:
                continue

            filename, file_bytes = download_mc_attachment(mc, url)
            if filename and file_bytes:
                try:
                    uploaded_info = upload_pdf_to_folder(token, DRIVE_ID, folder_id, filename, file_bytes)
                    # Build SharePoint download URL
                    sharepoint_link = uploaded_info.get("@microsoft.graph.downloadUrl")
                    if sharepoint_link:
                        mc_link_map[mc] = sharepoint_link
                except Exception as e:
                    print(f"❌ Upload failed for {filename}: {e}")

    # Save mapping
    with open(MC_LINKS_JSON, "w") as f:
        json.dump(mc_link_map, f, indent=2)
    print(f"\n✅ Saved M&C to SharePoint link map in: {MC_LINKS_JSON}")


if __name__ == "__main__":
    main()
