# Enterprise Analytics Portal — Deployment & Operations Guide (Zero-Azure & Enterprise Options)

## 1. Running Without Azure (Default Local / Self-Hosted Mode)
You do **not** need an Azure subscription or Entra ID tenant to run, host, or use the portal:
- **Authentication & RBAC**: Uses built-in HMAC-SHA256 signed Bearer sessions with role-based dataset permissions (`Admin`, `Executive`, `Analyst`, `Viewer`).
- **Data Connectivity**: Runs on the built-in columnar engine + DuckDB-WASM / Apache Arrow IPC in the browser, and supports **direct CSV, Excel (`.xlsx`), and JSON imports** exported from Power BI Desktop or Excel under **Semantic Models**.

## 2. Local Development
```bash
npm install
npm run dev
```
The Express + Vite full-stack server runs on `http://localhost:3000`.

## 3. Vercel Free Deployment
The repository includes `/vercel.json` and `/api/index.ts` so Vercel serves both the React SPA (`dist/`) and the Express backend (`/api/*`):
1. Push your repository to GitHub and import it in Vercel (Framework Preset: **Vite**).
2. Add a random `SESSION_SECRET` environment variable in **Vercel Project Settings -> Environment Variables** so session tokens remain valid across serverless instances.
3. Click **Deploy**.

## 4. Non-Azure Container Deployment (Docker / Linux VM / Cloud Run / Fly.io)
Build and run anywhere with Docker:
```bash
docker compose up --build -d
```
Or deploy directly to Google Cloud Run without Azure:
```bash
gcloud run deploy enterprise-analytics-portal \
  --source . \
  --port 3000 \
  --allow-unauthenticated
```

## 4. Optional Environment Variables
Copy `.env.example` to `.env` if you want to enable optional external integrations:
- `GEMINI_API_KEY`: Enables Gemini AI insight synthesis and natural language analytics.
- `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASS`: Enables live email delivery for scheduled reports via Gmail, Outlook, or corporate SMTP.
- `DATABASE_URL` and `REDIS_URL`: Optional PostgreSQL and Redis layers for externalized storage and distributed caching.
- `AZURE_TENANT_ID`, `AZURE_CLIENT_ID`, `AZURE_CLIENT_SECRET`, `POWERBI_WORKSPACE_ID`: Optional; only needed if connecting directly to a cloud Power BI Service workspace via Service Principal.
