# Vikrant Freight Automation — Web Application

This project migrates the existing Vikrant Freight Automation desktop workflow to a browser-based Excel upload application.

## What is preserved from the desktop project

- Two required Excel inputs: **Month Dump** and **Master File**.
- Required Month Dump headers: `Customer/Vendor Code`, `Billing Location`, `Shipping Location`, `Quantity`.
- Required Master headers: `BP Code`, `Billing Location`, `Shipping Location`, `fixed`, `10 Ton`, `15 Ton`.
- Matching key: normalized BP/customer code + billing location + shipping location.
- Existing first-match-wins behavior for duplicate master keys.
- Existing rate selection: use `10 Ton` when it contains a numeric value; otherwise use `15 Ton` when numeric.
- Existing freight rule: quantity up to the selected capacity uses fixed freight; quantity above capacity uses quantity × per-ton rate.
- Output columns appended to the Month Dump: `Status`, `Per ton`, `Total Freight`, `Freight As Per Transport`, `Difference`.
- `Freight As Per Transport` and `Difference` remain blank for manual entry, as in the desktop version.
- Unmatched records receive `Not Found` in the existing output fields.

The output filename is `Updated_Month_Dump.xlsx` or `.xlsm` based on the Month Dump extension.

## Architecture — important for Vercel

**Vercel hosts the frontend only.** The Python/openpyxl processing engine runs on a separate FastAPI backend (for example, a company-approved server or a private backend hosting service). Vercel's static frontend cannot execute this Python desktop logic itself.

```text
User browser
   │
   ├── Frontend (Vercel)
   │      └── Excel upload UI / sign-in / download
   │
   └── HTTPS API request
          │
          └── FastAPI backend (company-approved host)
                 ├── Password/session authentication
                 ├── Excel validation
                 ├── Existing freight calculation logic
                 └── Returns updated workbook
```

Uploaded workbooks are written to a temporary backend folder for processing and removed after the output is generated. The application does not keep uploaded workbooks, output workbooks, or a permanent run history. The current build is an Excel upload-and-download workflow, as requested.

## 1. Run locally on Windows

Install Python 3.10+.

Open PowerShell in the `backend` folder and run:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
$env:FREIGHT_APP_PASSWORD = "set-a-local-password"
$env:SESSION_SECRET = "set-a-long-random-local-secret"
$env:FRONTEND_ORIGIN = "http://localhost:5173"
$env:COOKIE_SECURE = "false"
uvicorn main:app --reload --port 8000
```

Then open a second terminal in the `frontend` folder and run a static server. For example, if Node.js is installed:

```bash
npx serve -l 5173 .
```

Open `http://localhost:5173` and sign in using the password set in `FREIGHT_APP_PASSWORD`.

## 2. Deploy the backend

Recommended: deploy `backend/` to a company-approved always-available HTTPS Python host. Render is one possible hosting option; an internal company server is preferable if the freight files contain confidential business data.

For a Render deployment:

1. Push this project to a private GitHub repository approved by Vikrant.
2. Create a new Render Web Service and set its Root Directory to `backend`.
3. Build command: `pip install -r requirements.txt`.
4. Start command: `uvicorn main:app --host 0.0.0.0 --port $PORT`.
5. Set environment variables:
   - `FREIGHT_APP_PASSWORD`: strong private access password.
   - `SESSION_SECRET`: long random secret (32+ characters).
   - `FRONTEND_ORIGIN`: exact Vercel frontend URL, e.g. `https://your-project.vercel.app`.
   - `COOKIE_SECURE`: `true`.
   - `MAX_FILE_MB`: `25`.
6. Confirm `https://YOUR-BACKEND/api/health` returns `{"status":"ok",...}`.

Do not use a free/sleeping backend for a business-critical workflow without confirming uptime, processing limits, data handling and company approval.

## 3. Deploy the frontend to Vercel

1. In `frontend/config.js`, replace the local API URL with the deployed backend URL:

```js
window.FREIGHT_API_BASE_URL = "https://YOUR-BACKEND-DOMAIN";
```

2. Push the project to a private GitHub repository.
3. Import the repository into Vercel.
4. Set the Vercel **Root Directory** to `frontend`.
5. Framework preset: Other.
6. Build command: leave blank.
7. Output directory: `.` (the frontend folder itself).
8. Deploy.
9. Copy the final Vercel URL into the backend's `FRONTEND_ORIGIN` environment variable and redeploy/restart the backend.

If using a Vercel preview URL, add that exact origin to `FRONTEND_ORIGIN` temporarily or use the production domain.

## Security and operating notes

- Do not upload real company freight files to a public demo or unapproved third-party service.
- Get management/IT approval for hosting and data processing before using real data.
- Keep the GitHub repository private. Never commit real Excel files, passwords, `.env` files, or customer data.
- Use HTTPS for the deployed backend and frontend. Production cookies require `COOKIE_SECURE=true`.
- The current password login is a simple shared-password gate, not company SSO or per-user role-based access. For wider rollout, add approved corporate identity/SSO and individual audit logging.
- File limit defaults to 25 MB per workbook; the backend can be configured with `MAX_FILE_MB`.
- `.xlsx` and `.xlsm` are accepted. Macro-enabled Month Dump output is saved as `.xlsm` with VBA preservation enabled.
- Test with copies of approved sample workbooks and manually verify a sample of fixed, variable, and Not Found rows before production use.

## Project structure

```text
Vikrant_Freight_Web_App/
├── backend/
│   ├── main.py
│   ├── freight_processor.py
│   ├── requirements.txt
│   └── render.yaml
├── frontend/
│   ├── index.html
│   ├── styles.css
│   ├── app.js
│   ├── config.js
│   ├── vercel.json
│   ├── package.json
│   ├── build.js
│   └── assets/logo.png
└── README.md
```
