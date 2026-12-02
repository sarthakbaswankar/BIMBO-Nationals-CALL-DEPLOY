# Cash Application API: Vercel deployment copy

This folder is the **deployment copy** of FASTAPI_MAIN for Vercel. It holds only what the API needs to run. The
code is the same as FASTAPI_MAIN as of 01-Dec-2026: Metro, Costco, Walmart, Loblaws and Sobeys.

Tests, sample files, payloads, local outputs and the Oracle `.env` stay in **FASTAPI_MAIN**. Change and test the
code there (or in TEST_ENV) first, then copy `api\` and `automation\` here.

## What is in this folder

| Path | What |
|---|---|
| `api\index.py` | The FastAPI app (Vercel entry point) |
| `automation\` | The processing code for the four customers |
| `Set of rules for automation\` | Rules workbook; its Parameters sheet is read on every request |
| `requirements.txt` | Python packages that Vercel installs |
| `.python-version` | Python 3.12 |
| `vercel.json` | One function. All URLs go to it. It can run for up to 300 seconds |
| `.vercelignore` | Uploads only the items above |
| `.gitignore` | Keeps `.env`, `.venv`, `Output` and caches out of GitHub |

## Deploy to Vercel

### Option A: through GitHub (no extra software; Git is already installed)

1. Create an **empty private** repository on github.com, for example `bimbo-cash-app-api`. Don't add a README,
   `.gitignore` or licence.
2. Push this folder from PowerShell:
   ```
   cd "C:\Users\Sarthak Basawankar\OneDrive - acsesolutions.com\Desktop\Bimbo National Customers\CODES\FASTAPI_MAIN - Vercel"
   git init
   git add .
   git status
   git commit -m "Cash application API for Vercel"
   git branch -M main
   git remote add origin https://github.com/<your-account>/bimbo-cash-app-api.git
   git push -u origin main
   ```
   Before you commit, check that `git status` lists only the files in the table above.
3. On vercel.com, sign in and choose **Add New... > Project**.
4. Import the GitHub repository. Allow Vercel access to it if asked.
5. On the configure screen:
   - **Framework Preset:** leave it as **Other**, or FastAPI if Vercel suggests it.
   - **Root Directory:** `./`
   - Leave the build and output settings empty.
6. Open **Environment Variables** and add these (see the table below for details):
   - `API_KEY`: any long secret, recommended.
   - `CORS_ORIGINS`: optional.
7. Click **Deploy**. The first build takes about 1–3 minutes while it installs pandas and the other packages.
8. Afterwards, every `git push` to `main` deploys again on its own.

### Option B: Vercel CLI (needs Node.js)

1. Install Node.js LTS from nodejs.org.
2. In PowerShell:
   ```
   npm install -g vercel
   cd "...\FASTAPI_MAIN - Vercel"
   vercel login
   vercel          # first time: answer the questions, creates a preview deployment
   vercel env add API_KEY production
   vercel --prod   # production deployment
   ```

### Check it

| Open | Expected |
|---|---|
| `https://<project>.vercel.app/health` | `{"status":"ok"}` |
| `https://<project>.vercel.app/` | Service description, customers and whether the closed-invoice check is on |
| `https://<project>.vercel.app/docs` | Interactive page. Choose a customer, pick the two files, click Execute |

When `API_KEY` is set, type the key in the **x-api-key** field on `/docs`. From Postman or curl, send it as the
`X-API-Key` header:
```
curl -X POST https://<project>.vercel.app/process_national_customers/upload ^
     -H "X-API-Key: <your key>" -F customer=Loblaws ^
     -F "raw_remittance=@LOBLAWS_NAC2020094821_090826 Remittance.xlsx" ^
     -F "open_item_report=@Open Item report Loblaws.xlsx" -o loblaws_output.xlsx
```

## Settings (Vercel > Project > Settings > Environment Variables)

| Variable | Needed? | What it does |
|---|---|---|
| `API_KEY` | Recommended | Callers must send this value in the `X-API-Key` header. Without it, anyone with the URL can use the API |
| `CORS_ORIGINS` | Optional | Browser apps that may call the API, comma-separated, e.g. your Oracle Visual Builder URL. Default: any |
| `ORACLE_*` | For the closed-invoice check | Every line of the local `.env` file (see below) |

After changing a variable, redeploy: **Deployments > ... > Redeploy**.

## Oracle closed-invoice check on Vercel

The `.env` file is **never** uploaded or pushed. Vercel gets the same values as encrypted Environment Variables
instead:

1. Open `FASTAPI_MAIN\.env` in Notepad and copy everything **except** the comment lines (`#`).
2. In Vercel, go to **Project > Settings > Environment Variables**. Paste the copied text into the **Key** field:
   Vercel splits `KEY=VALUE` lines into separate variables. Choose the environments (Production and Preview) and
   click **Save**.
3. Set `ORACLE_PASSWORD` to **Sensitive**, so nobody can read it back in the dashboard.
4. Redeploy. `https://<project>.vercel.app/` should then show
   `"closed_invoice_check": "on (login from environment variables)"`.

The code reads the `.env` file when there is one (local runs) and the `ORACLE_*` environment variables otherwise.
On Vercel, the answer cache is kept in `/tmp`, so it only lasts while the function instance stays warm. The check
adds time: the Metro sample takes about 30 seconds with it instead of 8.

To switch the check off without removing the login, add `CLOSED_INVOICE_API` = `0`.

## Limits to know

- **Request size:** Vercel accepts at most **4.5 MB per request**, which means the remittance plus the open item
  report together. The base64 JSON endpoint makes files about a third larger, so use
  `/process_national_customers/upload` (form-data) for large files. A larger open item report needs filtering
  first, for example to the customer's bill-tos.
- **Time:** a request may run for up to 300 seconds. The samples take 3–8 seconds locally. A large Loblaws file
  can take 1–2 minutes.
- **Closed-invoice check (Oracle):** on only when the `ORACLE_*` variables are set (see above). Vercel must be able
  to reach the Oracle URL over the internet. Vercel has no fixed IP address, so an Oracle IP allowlist would block
  it.
- **Plan:** Vercel's free Hobby plan is for non-commercial use. Use a Pro or company team account for business use.
- **Data:** the remittance and the open item report are processed in the function's temporary folder and deleted
  after the response. Nothing is stored.

## API (same as FASTAPI_MAIN)

- `POST /process_national_customers/upload` (form-data):
  - `customer`: metro | costco | walmart | loblaws | sobeys
  - `raw_remittance`: file
  - `open_item_report`: file
  - optional: `remittance_name`, and `output` = excel (default) | json | base64
- `POST /process_national_customers` (JSON): the same fields, with the files as base64.
- `GET /`, `GET /health`, `GET /docs`.
- Errors are always returned as `{"status": "error", "code": ..., "detail": "..."}`.

## Run this copy locally (optional)

```
py -3.12 -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt uvicorn
.venv\Scripts\python -m uvicorn api.index:app --reload
```
