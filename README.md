# Liturgo — Automated Mass Presentation Generator

Generate projection-ready Sunday Mass PowerPoint (`.pptx`) presentations from templates stored in Supabase Storage and hymn lyrics stored in Supabase PostgreSQL.

## Project Structure

```text
Liturgo/
├── api/
│   └── generate-ppt.py          # Python serverless function (downloads template, fills slides, sends Telegram alert)
├── frontend/
│   ├── public/
│   │   ├── liturgo.png          # Logo & favicon
│   │   └── google02b59933b13f439f.html
│   └── src/
│       ├── main.jsx             # React entry point
│       ├── App.jsx              # Main page state & PPT generation trigger
│       ├── components/          # UI components (HymnCombobox, SectionSelector, AddHymnModal, Icons)
│       ├── lib/                 # Supabase client & Mass section helpers/constants
│       └── styles/              # Global & component CSS (index.css, App.css)
├── requirements.txt             # Python dependencies (Vercel + local backend)
├── vercel.json                  # Vercel build & serverless routing configuration
└── .python-version              # Python 3.12 runtime pin
```

## How It Works

1. **Frontend → Supabase**: The React app fetches `churches`, `templates`, and `hymns` directly from Supabase PostgreSQL, and inserts newly added hymns directly into `hymns`.
2. **Frontend → Python API (`POST /api/generate-ppt`)**: When you click **Generate Presentation**, the frontend sends the selected template URL, formatting settings, Mass date, and chosen hymns/verses as JSON.
3. **Python Backend (`api/generate-ppt.py`)**: Downloads the `.pptx` template into memory, replaces `{{DATE}}` / `{{LYRICS}}` / `{{TITLE}}` placeholders, duplicates slides for multi-verse hymns or optional hymn slots, optionally notifies Telegram, and returns `Mass_PPT.pptx`.

## Local Development

### 1. Start the Python backend (port `8000`)
```bash
pip install -r requirements.txt
python api/generate-ppt.py
```

### 2. Start the React frontend (port `5173`)
```bash
cd frontend
npm install
npm run dev
```
Vite automatically proxies `/api/*` requests to `http://localhost:8000`.

## Vercel deployment

Use the repository root as the Vercel Root Directory so the deployment includes
both `api/generate-ppt.py` and the frontend. Use the build command and output
directory from `vercel.json`. Vercel serves the single page at `/` and the
Python function at `/api/generate-ppt` through file-based routing.

To check a deployment without generating a deck, send an empty JSON object.

```bash
curl -i -H 'Content-Type: application/json' -d '{}' https://liturgo.vercel.app/api/generate-ppt
```

Expect HTTP 400 with `Missing required field: template_url`. A 405 or HTML
response means the request did not reach the expected POST handler. Check
that the deployment lists the Python function and uses the repository root.
