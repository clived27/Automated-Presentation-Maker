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
