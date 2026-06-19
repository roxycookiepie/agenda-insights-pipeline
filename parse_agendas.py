import os
import requests
import fitz
import re
from msal import ConfidentialClientApplication
from dotenv import load_dotenv
import json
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

openai.api_type = "azure"
openai.api_version = "2024-02-01"
openai.api_base = os.getenv("AZURE_OPENAI_ENDPOINT")
openai.api_key = os.getenv("AZURE_OPENAI_KEY")
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT")
print(f"Using OpenAI deployment: {AZURE_OPENAI_DEPLOYMENT}")


# -------------------- M&C Parsing Config --------------------
KEYWORDS = [
    "engineering agreement", "amendment"
]
ITEM_SPLIT_PATTERN = re.compile(r"(?=\n?\d+\.\s)")
MC_PATTERN = re.compile(r"M&C\s*(\d{2}-\d{4})", re.IGNORECASE)
SECTION_PATTERN = re.compile(
    r"E\.\s*Award of Contract\s*-\s*Consent Items(.*?)PRESENTATIONS BY THE CITY SECRETARY\s*-\s*CONSENT ITEMS",
    re.DOTALL | re.IGNORECASE
)

# -------------------- Auth & Graph Utilities --------------------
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
    items = response.json()["value"]
    return [item for item in items if item.get("folder")]

def list_pdfs_in_folder(token, drive_id, folder_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{folder_id}/children"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    items = response.json()["value"]
    return [item for item in items if item["name"].endswith(".pdf")]

def download_pdf_bytes(token, drive_id, item_id):
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    response.raise_for_status()
    return response.content

# -------------------- Parsing Logic --------------------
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
    """Returns True if GPT-4o classifies this agenda item as relevant."""
    try:
        response = openai.ChatCompletion.create(
            engine=AZURE_OPENAI_DEPLOYMENT,
            messages=[
                {
                    "role": "system",
                    "content": (
                        "You are an assistant that reviews city council agenda items and identifies whether they are "
                        "relevant to engineering agreements or engineering agreement amendments. "
                        " To be relevant to one of those, they must have been done by an engineering company. "
                        " Do not include all contracts (for example, do not include city secretary contracts, contract projects, or community facility agreements), only engineering agreements and their amendments."
                        "Respond only with 'Yes' or 'No'."
                    )
                },
                {
                    "role": "user",
                    "content": item_text
                }
            ],
            temperature=0,
            max_completion_tokens=500
        )
        result = response["choices"][0]["message"]["content"].strip().lower()
        return "yes" in result
    except Exception as e:
        print(f"⚠️ Error from OpenAI relevance check: {e}")
        return False

def extract_mc_items(text):
    items = ITEM_SPLIT_PATTERN.split(text.replace("\r", ""))
    relevant = []

    for item in items:
        item_clean = item.strip()
        if not item_clean or "$" not in item_clean:
            continue

        match = MC_PATTERN.search(item_clean)
        if not match:
            continue

        # Use GPT to evaluate relevance
        if is_mc_relevant(item_clean):
            relevant.append(f"M&C {match.group(1)}")

    return relevant



def parse_agenda(pdf_bytes):
    text = extract_text(pdf_bytes)
    mcs = extract_mc_items(text)  # <-- use Copilot now
    links = extract_links(pdf_bytes)
    return [{"mc": mc, "url": links.get(mc)} for mc in mcs]



# -------------------- Main Runner --------------------
def main():
    token = get_graph_token()
    folders = list_child_folders(token, DRIVE_ID, AGENDA_DOCS_PARENT_ID)
    print(f"\n📁 Found {len(folders)} agenda date folders.")

    all_results = {}

    for folder in folders:
        folder_name = folder["name"]
        folder_id = folder["id"]
        pdfs = list_pdfs_in_folder(token, DRIVE_ID, folder_id)
        if not pdfs:
            print(f"⚠️ No PDFs in folder {folder_name}")
            continue

        print(f"\n📄 {folder_name}/{pdfs[0]['name']}")
        try:
            pdf_bytes = download_pdf_bytes(token, DRIVE_ID, pdfs[0]["id"])
            results = parse_agenda(pdf_bytes)
            all_results[pdfs[0]["name"]] = results  # <-- store by filename

            if results:
                for item in results:
                    print(f"  - {item['mc']} → {item['url'] or 'No link'}")
            else:
                print("  ⚠️ No relevant M&C items found.")
        except Exception as e:
            print(f"❌ Failed to parse {folder_name}: {e}")

    # ✅ Save to file
    with open("parsed_results.json", "w") as f:
        json.dump(all_results, f, indent=2)


if __name__ == "__main__":
    main()
