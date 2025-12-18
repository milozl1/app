# Excel Data Analyzer Pro — Workspace

This repository is an initial scaffold for Excel Data Analyzer Pro.

What was added:
- `FISA_TEHNICA_DETALIATA.md` (technical spec)
- `ARCHITECTURE.md` (reworked architecture for versatile uploads)
- `package.json` (workspace-level scripts)
- `backend/requirements.txt` (Python deps)
- `backend/app.py` (minimal Flask sample inference API)

Next steps:
- Build frontend `frontend/` React + TypeScript app with Upload, Preview, Schema Mapping UI.
- Implement the full detection engine (pattern and semantic passes) both client-side and server-side.
- Implement recommendation engine and PDF export.

Quick start (backend):

1. Create and activate a Python virtual environment.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r backend/requirements.txt
python backend/app.py
```

2. Hit `http://localhost:5000/health` to verify.

Gitpod (cloud sandbox)

1. Push this repository to GitHub (public or private).
2. Open Gitpod with:

```text
https://gitpod.io/#https://github.com/<your-user>/<your-repo>
```

Gitpod will automatically install dependencies and start the backend (Flask) on port `5000` and the frontend (Vite) on port `5173`. Use the Ports preview to open either service.

