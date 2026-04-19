# V360 → SAP Fiori RPA Automation

A Python-based RPA tool that automates the daily fiscal document processing workflow between **Virtual360** (a Brazilian fiscal document management platform) and **SAP Fiori** (ERP). Built with Playwright and Flet.

---

## The Problem

The finance team had to manually process dozens of fiscal documents every day:

1. Open Virtual360, filter documents by business unit and due date
2. For each document: read supplier, company code, and accounting document number
3. Open SAP Fiori → "Manage Line Items", search the document
4. Determine the correct payment method (TED, PIX, Boleto) based on the supplier's bank
5. For capital expenditure (CAPEX) documents: navigate into the accounting entry, check WBS Element values, and select a different bank channel
6. Fill in due date, payment method, house bank, assignment field, and a reference note
7. Confirm

This process was error-prone, slow (30–90 seconds per document), and performed daily on batches of 20–80 documents.

---

## The Solution

A single Python script (`main.py`) launches a **Flet GUI** that:

- Lets the user select which business units to process
- Shows auth session status (V360 and SAP)
- Runs the full automation end-to-end in a background thread
- Streams a real-time color-coded log to the UI
- Shows a completion summary (success / already processed / not found / errors)

The core automation (`V360.py`) handles:

- Scraping the V360 tax document table (with pagination)
- Persisting browser sessions to avoid repeated logins
- SAML/Azure SSO fallback if the V360 session expires
- Filling SAP Fiori forms field-by-field with smart waits (no blind sleeps)
- CAPEX classification logic per company
- Payment method routing per supplier and bank
- Caching supplier bank keys fetched from SAP to avoid redundant navigation

---

## Architecture

```
                    ┌─────────────────────┐
                    │   main.py (Flet GUI) │
                    │  Company selector    │
                    │  Real-time log       │
                    │  Config editor       │
                    └────────┬────────────┘
                             │ runs in background thread
              ┌──────────────┴──────────────┐
              │                             │
    ┌─────────▼──────────┐      ┌──────────▼──────────┐
    │  V360.py → v360()  │      │  V360.py → sap()    │
    │  Playwright scraper │      │  Playwright form fill│
    │  Reads V360 table   │      │  SAP Fiori UI5       │
    └─────────┬──────────┘      └──────────┬──────────┘
              │                             │
    ┌─────────▼──────────┐      ┌──────────▼──────────┐
    │  base_empresas.xlsx │      │  fornecedores.xlsx   │
    │  Company → bank map │      │  Supplier → payment  │
    └────────────────────┘      └────────────────────────┘
```

**Data flow:**
```
V360 (browser) → pandas DataFrame → SAP Fiori (browser) → form submit
```

---

## Tech Stack

| Library | Purpose |
|---|---|
| [Playwright](https://playwright.dev/python/) | Browser automation (Chromium) |
| [Flet](https://flet.dev/) | Cross-platform desktop GUI |
| [Pandas](https://pandas.pydata.org/) | Table parsing and Excel I/O |
| [openpyxl](https://openpyxl.readthedocs.io/) | Excel file read/write |

---

## Features

- **GUI company selector** — checkbox grid showing all business units; select/deselect before each run
- **Auth status badges** — green/amber icons showing whether saved sessions exist
- **Tabbed config editor** — edit all settings in-app (URLs, timeouts, file paths, CAPEX threshold)
- **Session persistence** — Playwright `storage_state` saves cookies after first login; no re-authentication on subsequent runs
- **SAML/Azure SSO fallback** — if V360 session expires, automatically attempts login via Azure AD
- **CAPEX classification** — reads accounting line items in SAP to determine if payment should use the CAPEX bank channel
- **Payment method routing** — per-supplier lookup (TED / PIX / Boleto) with special handling for Itaú vs. other banks
- **Supplier bank key caching** — when a supplier's payment method is unknown, navigates to the SAP supplier master to fetch the bank key, writes it back to `fornecedores.xlsx`, and caches in memory for the session
- **Retry decorator** — wraps critical network operations with configurable retries and delays
- **Smart waits** — uses `wait_for_selector` and `wait_for_function` throughout; no blind `sleep()` calls
- **Real-time log viewer** — color-coded output streamed from the automation thread to the Flet UI via a queue

---

## Setup

### Prerequisites

- Python 3.11+
- Windows (SAP Fiori UI element IDs are tested on Windows Chrome)

### Installation

```bash
# Clone the repo
git clone https://github.com/your-username/V360_SAP_Public.git
cd V360_SAP_Public

# Create virtual environment
python -m venv venv
venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt

# Install Chromium (done automatically on first run, but you can do it manually)
python -m playwright install chromium
```

### Configuration

Edit `config.ini` with your system URLs and user ID:

```ini
[URLS]
url_v360 = https://yourcompany.virtual360.io/nf/tax_documents?current_user=YOUR_USER_ID&...
url_sap  = https://fiori.sap.yourcompany.com/sap/bc/ui2/flp/FioriLaunchpad.html#ZSupplier-ZmanageLineItems

[AVANCADO]
current_user = YOUR_USER_ID
capex_threshold = 0.9
```

You can also edit all settings from inside the app via the **⚙ Configurações** button.

### Data Files

#### `base_empresas.xlsx` — Company → Bank mapping

Sheet name: `Plan1`

| Column | Description |
|---|---|
| `EMPRESA` | SAP company code (e.g., `C001`) — must match values returned by V360 |
| `BANCO` | SAP House Bank code for standard payments (e.g., `BANKPJ01`) |
| `CAPEX` | SAP House Bank code for capital expenditure payments. Leave empty if the company never uses CAPEX routing. |

**CAPEX routing logic:**

The script uses different CAPEX detection rules per company:

- **Companies C002, C003, C004** — CAPEX bank is used when the sum of all WBS Element line items exceeds **90%** of the total payable amount (configurable via `capex_threshold` in `config.ini`).
- **Company C001** — CAPEX bank is used when the accounting document contains a line item whose WBS Element code starts with a specific prefix (hardcoded as `CPAC001E001` — replace with your company's actual prefix in `V360.py`).
- **All other companies** — CAPEX bank is never triggered; standard bank is always used.

> This dual-bank logic exists because capital projects are funded through a separate bank account in SAP, requiring a different payment channel than operating expenses.

#### `fornecedores.xlsx` — Supplier → Payment Method mapping

Sheet name: `Sheet1`

| Column | Description |
|---|---|
| `FORNECEDOR` | SAP Vendor code (string, e.g., `100001`) |
| `NOME` | Vendor name — optional, for human readability only |
| `BANCO` | Brazilian bank routing code (e.g., `341` = Itaú, `237` = Bradesco, `033` = Santander) |
| `DEMAIS` | Payment method when the **company's house bank ≠ Itaú** — values: `T` (TED), `X` (PIX), `D` (Itaú TED channel) |
| `ITAU` | Payment method when the **company's house bank = Itaú** — same values |

**Why two payment method columns?**

The company's SAP configuration has separate payment channels for Itaú vs. all other banks. Because a supplier's payment routing code may differ depending on which bank account the payment originates from, each supplier has two entries — one for Itaú-originated payments and one for all others.

If a supplier is not in the table (column `FORNECEDOR` not found), the script navigates to the SAP Supplier Master, reads the first bank key from the "Bank Data" table, and writes the result back to `fornecedores.xlsx` automatically.

---

## Authentication

The script uses Playwright's `storage_state` to persist sessions between runs. Two session files are required:

| File | Purpose |
|---|---|
| `auth_state.json` | V360 / Virtual360 session |
| `auth_state2.json` | SAP Fiori session |

**First run:** If either file is missing, the browser opens at the login page and waits for you to log in manually (default timeout: 2 minutes). After login, the session is saved automatically.

**Session renewal:** If V360 detects an expired session, it first attempts automatic SAML/Azure SSO re-authentication. If that also fails, it falls back to manual login.

To force a re-login, simply delete the corresponding `.json` file.

> **Security:** Never commit real `auth_state.json` / `auth_state2.json` files. They contain active session cookies equivalent to a logged-in browser. The `.gitignore` in this repo already excludes them.

---

## Running

```bash
# GUI mode (recommended)
python main.py

# Or using the batch script
Executar.bat
```

---

## Unit Tests

```bash
python test_v360_static.py
```

Tests cover: URL builder, DataFrame parser, house bank lookup, payment method routing, config loading, and documented edge cases (NaN values, missing accounts, zero division guards).

---

## Project Structure

```
V360_SAP_Public/
├── main.py               # Flet GUI entry point
├── V360.py               # Core automation: V360 scraper + SAP form filler
├── test_v360_static.py   # Unit tests (no browser required)
├── config.ini            # Configuration (edit with your values)
├── base_empresas.xlsx    # Company → bank mapping (sample data included)
├── fornecedores.xlsx     # Supplier → payment method mapping (sample data included)
├── auth_state.json       # V360 session (auto-generated, not committed)
├── auth_state2.json      # SAP session (auto-generated, not committed)
├── requirements.txt      # Python dependencies
└── Executar.bat          # Windows launcher script
```

---

## License

MIT
