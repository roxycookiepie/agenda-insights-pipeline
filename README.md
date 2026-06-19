# Agenda Insights Pipeline

An automated **4-stage data pipeline** deployed as an **Azure Function App** that scrapes city council meeting agendas, extracts engineering project opportunities using LLM classification, and persists structured data to SQL Server. Runs on a weekly scheduled trigger (every Tuesday at 8:00 AM UTC).

## What It Does

Municipal governments publish engineering project opportunities in city council agendas — but finding them requires reading hundreds of pages of PDFs manually. This pipeline automates that end-to-end.

```
Step 1: Scrape    → Discover and download agenda PDFs from city websites
Step 2: Parse     → Extract text via PyMuPDF, identify M&C references via regex, apply LLM classification
Step 3: Download  → Retrieve linked M&C (Motion & Communication) documents from SharePoint
Step 4: Extract   → LLM-based structured extraction → SQL Server
```

## Architecture

- **Trigger**: Azure Function App timer (NCRONTAB `0 0 8 * * 2`)
- **Also available as**: Flask REST API (`/run_pipeline`, `/step1_agendaScraper`, etc.) for on-demand runs
- **Auth**: MSAL `ConfidentialClientApplication` for Microsoft Graph / SharePoint access
- **PDF parsing**: PyMuPDF (`fitz`) for text extraction; regex for M&C number identification
- **LLM**: Azure OpenAI for agenda item classification and opportunity extraction
- **Storage**: SharePoint (document storage), Azure Blob Storage, SQL Server (structured output)

## Extracted Fields

Each identified engineering opportunity is stored with:

| Field | Description |
|-------|-------------|
| City | Municipality name |
| Meeting date | Council meeting date |
| Item number | Agenda item / M&C reference |
| Category | Engineering discipline (bridge, drainage, transportation, etc.) |
| Consultant | Engineering firm referenced |
| Estimated cost | Project cost if stated |
| Discipline | Specific engineering sub-discipline |
| Region | Geographic region |

## Setup

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Configure environment

Copy `.env.example` to `.env` and fill in your values:

```bash
cp .env.example .env
```

### 3. Run locally (Flask)

```bash
python app.py
```

### 4. Deploy to Azure Functions

```bash
func azure functionapp publish <your-function-app-name>
```

## Environment Variables

See `.env.example` for all required variables:

```
AZURE_CLIENT_ID        - Service principal for Microsoft Graph
AZURE_CLIENT_SECRET    - Service principal secret
AZURE_TENANT_ID        - Azure AD tenant ID
SHAREPOINT_SITE_HOSTNAME - e.g. yourcompany.sharepoint.com
SHAREPOINT_SITE_PATH   - e.g. sites/YourSite
DRIVE_ID               - SharePoint document library drive ID
AGENDA_DOCS_PARENT_ID  - Parent folder item ID for agenda documents
SQL_SERVER             - SQL Server hostname
SQL_DATABASE           - Database name
SQL_USERNAME           - SQL login
SQL_PASSWORD           - SQL password
AZURE_OPENAI_KEY       - Azure OpenAI API key
AZURE_OPENAI_ENDPOINT  - Azure OpenAI endpoint
AZURE_OPENAI_DEPLOYMENT - Deployment name (e.g. gpt-4o)
PIPELINE_API_KEY       - Optional API key for Flask endpoint auth
```

## Project Structure

```
├── function_app.py           # Azure Function App entry point (timer trigger)
├── app.py                    # Flask REST API (on-demand runs)
├── pipeline/
│   ├── step1_agendaScraper.py  # Web scraping — city agenda discovery & download
│   ├── step2_parseAgendas.py   # PDF text extraction + LLM classification
│   ├── step3_downloadMCs.py    # M&C document retrieval from SharePoint
│   └── step4_parseMCs.py       # Structured extraction → SQL
├── utils/                    # Shared helpers
├── requirements.txt          # Python dependencies
├── host.json                 # Azure Functions host configuration
└── .env.example              # Environment variable template
```
