# Excel Gemini MCP Bridge

Connect **Google Gemini** (`google-genai`), a full-featured **Excel MCP server** (`excel-mcp-server` over Streamable HTTP), and an **Excel Office Add-in task pane** (React `.jsx` + Office.js) using a **staging-copy isolation pattern** so live Excel file locks and disk/memory collisions do not happen.

---

## Architecture

```text
Excel (in-memory cells)
   │  Excel.run (read selection / write formulas)
   ▼
Task Pane (React .jsx)  ──►  FastAPI / Gemini Agent (127.0.0.1:8000)
                                 │
                                 ├─► Structured diff preview (values / formulas)
                                 └─► excel-mcp-server (127.0.0.1:8017/mcp) on STAGING copies only
```

* **Excel Task Pane (`addin/`):** Reads the active selection via `Excel.run` (`values` and `formulas`), sends it to FastAPI for a previewed diff, and applies approved edits (`range.formulas` vs. `range.values`).
* **FastAPI + Gemini Bridge (`backend/app.py`):** Serves `POST /agent/analyze` with structured JSON output (`summary` + `updates`) and copies flushed workbooks into `backend/staging/` when MCP work is requested.
* **Excel MCP Server (`excel-mcp-server`):** Runs as a separate Streamable HTTP process (`http://127.0.0.1:8017/mcp`) scoped to `./backend/staging` for heavy workbook operations (charts, PivotTables, audits, formula checks).

---

## Project Structure

```text
excel-gemini-bridge/
├── .env                          # Copy from .env.example (DO NOT commit)
├── .env.example
├── .gitignore
├── README.md
├── backend/
│   ├── requirements.txt
│   ├── app.py                    # FastAPI bridge: Gemini loop + staging helper
│   ├── client.py                 # Standalone Gemini MCP client (optional CLI test)
│   ├── excel_server.py           # Optional starter FastMCP server (stdio)
│   ├── data/                     # Optional local files for excel_server.py
│   └── staging/                  # Flushed workbook copies for excel-mcp-server
└── addin/
    ├── package.json
    ├── vite.config.js            # HTTPS dev server using office-addin-dev-certs
    ├── manifest.xml              # Office Add-in manifest (HTTPS + bumped <Version>)
    ├── taskpane.html             # Hosts Office.js and mounts Taskpane.jsx
    ├── public/
    │   └── manifest.xml          # Mirror copy served at /manifest.xml by Vite
    └── src/
        ├── main.jsx              # Office.onReady() bootstrap
        └── Taskpane.jsx          # Selection reader, preview diff, and Excel.run writer
```

---

## Prerequisites

* **Python 3.10+** (inside a virtual environment, e.g., `excel-gemini-bridge-env`)
* **Node.js & npm** (for Vite and `office-addin-dev-certs`)
* **Gemini API key** from Google AI Studio
* **Microsoft Excel** (Microsoft 365 / desktop build supporting web add-ins or Trusted Add-in Catalogs, or Excel on the web)

---

## Step-by-Step Setup

### 1. Environment Variables & `.gitignore`

Copy `.env.example` to `.env` in the repository root and add your key:

```env
GEMINI_API_KEY=your_api_key_here
```

Ensure `.gitignore` includes:

```gitignore
.env
backend/staging/
backend/data/
__pycache__/
addin/node_modules/
```

### 2. Python Dependencies & `excel-mcp-server`

Activate your virtual environment and install both `requirements.txt` and `excel-mcp-server`:

```cmd
cd C:\Users\SG704\projects\excel-gemini-bridge
pip install -r backend\requirements.txt
pip install excel-mcp-server
excel-mcp-server --help
```

*(Optional alternative: if you prefer `uvx`, install `uv` via PowerShell `powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"`, open a new terminal, and use `uvx excel-mcp-server ...`.)*

Make sure the staging directory exists:

```cmd
mkdir backend\staging
```

### 3. Trust Local HTTPS Certs (Windows Dev)

Office Add-ins refuse untrusted self-signed `https://localhost` certificates. Install and verify Microsoft's official `office-addin-dev-certs` in `CurrentUser` scope (do not use `--machine` unless required):

```powershell
npx office-addin-dev-certs install
npx office-addin-dev-certs verify
```

* **Restart Excel** after trusting the CA so its embedded webview picks up the certificate store.
* Keep **one origin consistent everywhere**: `https://localhost:3000`.
* When you are finished developing and want to remove the dev CA: `npx office-addin-dev-certs uninstall` (you can also audit via `certmgr.msc` → Current User → Trusted Root Certification Authorities).

## Running the Stack (3 Terminals)

Run each process in its own terminal window and leave all three open.

### Terminal 1 — Staged MCP Server (`127.0.0.1:8017`)

```cmd
cd C:\Users\SG704\projects\excel-gemini-bridge
excel-mcp-server streamable-http --allow-dir .\backend\staging
```

*(By default `--log-level` is `WARNING`, so healthy startup looks quiet. Add `--log-level INFO` if debugging.)*

Quick health check from another terminal:

```cmd
curl -i http://127.0.0.1:8017/mcp
```

Expected response: `HTTP/1.1 400 Bad Request` with `{"jsonrpc":"2.0","id":null,"error":{"code":-32600,"message":"Bad Request: Missing session ID"}}` and an `mcp-session-id` header. This confirms the server is up and listening.

### Terminal 2 — FastAPI + Gemini Bridge (`127.0.0.1:8000`)

```cmd
cd C:\Users\SG704\projects\excel-gemini-bridge\backend
uvicorn app:app --host 127.0.0.1 --port 8000 --reload
```

### Terminal 3 — HTTPS Task Pane Dev Server (`https://localhost:3000`)

```cmd
cd C:\Users\SG704\projects\excel-gemini-bridge\addin
npm run dev
```

---

## Sideloading Into Excel

1. **Check HTTPS in Edge first:** Open `https://localhost:3000/taskpane.html` and `https://localhost:3000/manifest.xml`—confirm zero certificate warnings.
2. **Option A (Standard):** Go to **Insert → Add-ins → Upload My Add-in** (or **Developer → Add-ins → Manage My Add-ins / Upload My Add-in**) and select `addin\manifest.xml`.
3. **Option B (Desktop Excel without Upload button — Trusted Add-in Catalog):**
   * Create a folder (e.g., `C:\Users\SG704\projects\excel-gemini-bridge\addin-catalog`) and copy `manifest.xml` into it.
   * Right-click the folder → **Properties → Sharing → Share…** and grant **Read** access to your Windows user so it has a UNC path like `\\<YOUR-PC-NAME>\addin-catalog`.
   * In Excel, go to **File → Options → Trust Center → Trust Center Settings… → Trusted Add-in Catalogs**.
   * Paste the UNC path into **Catalog Url:**, click **Add catalog**, and check **Show in Menu**.
   * *(Optional)* Check **Next time Office starts, clear all previously-started web add-ins cache**.
   * Click **OK**, close **all** Excel windows, and reopen Excel.
   * Open **Developer → Add-ins** (the hexagon icon) → **Shared Folder** → select **Gemini Excel Bridge** → **Add**.

---

## Verification Checklist

1. **CORS preflight check:**

   ```cmd
   curl -i -X OPTIONS http://127.0.0.1:8000/agent/analyze -H "Origin: https://localhost:3000" -H "Access-Control-Request-Method: POST"
   ```
2. **FastAPI + Gemini POST check:**

   ```cmd
   curl -i -X POST http://127.0.0.1:8000/agent/analyze -H "Content-Type: application/json" -d "{\"prompt\":\"Summarize this column\",\"sheet_name\":\"Sheet1\",\"address\":\"A1:A5\",\"values\":[[10],[20],[30],[40],[50]],\"formulas\":[[10],[20],[30],[40],[50]]}"
   ```

   Expect `HTTP/1.1 200` and a JSON `plan` containing `summary` and `updates`.
3. **Live sheet read / preview / apply:**
   * Select a **populated** range in Excel (e.g., `C2:C30` or `A1:D30`—do not leave an empty cell selected).
   * Enter a prompt in the **Gemini Excel Bridge** task pane (e.g., *"Add an AVERAGE formula for CGPA in C31 and label it in B31."*).
   * Click **Preview with Gemini**, confirm the proposed diff appears without mutating the sheet, then click **Apply to Sheet** and verify live formulas (`=SUM(...)`, `=AVERAGE(...)`) evaluate properly.
4. **Staged MCP check:**
   * Save your workbook, copy it into `backend\staging\`, and run MCP tool calls against `http://127.0.0.1:8017/mcp` rather than the open file.

---

## Guardrails & Troubleshooting

* **Never point MCP at an open workbook:** Live `Excel.run` edits mutate memory while `openpyxl`/MCP reads disk. Always work on flushed copies inside `backend\staging\`.
* **Keep secrets server-side:** Never put `GEMINI_API_KEY` or MCP auth tokens inside `manifest.xml` or `.jsx` files.
* **ADD-IN ERROR (network/connectivity warning):** Confirm `npm run dev` is running on `https://localhost:3000`, verify `office-addin-dev-certs verify` passes, and check for VPN/proxy/firewall blocks.
* **Manifest changes not showing up:** Bump `<Version>` in `manifest.xml`, clear the Office web add-in cache in Trust Center, and restart Excel.
* **Formulas appear as literal text:** Confirm the backend returns `"kind": "formulas"` with leading `=` strings and that Excel calculation mode is set to Automatic.