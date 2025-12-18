# Architecture — Excel Data Analyzer Pro (Reworked)

## Goals
- Accept any tabular data upload: Excel (.xlsx/.xls), CSV, TSV, JSON (array-of-objects), HTML tables, exported SQL/CSV, and compressed archives containing tables.
- Provide a professional UX: streaming preview, column mapping, manual overrides, schema templates, and audit logs.
- Modular backend: pluggable parsers and detection engines to allow offline privacy-friendly processing or centralized cloud processing.
- Fast, robust type detection and visualization recommendations per the FIȘĂ TEHNICĂ.

## High-level Design

- Frontend: React 18 + TypeScript; components for Upload, Preview, Schema Mapping, Recommendations, Insights.
- Backend: Python Flask (or FastAPI later) microservice exposing `/upload`, `/analyze`, `/recommend`, `/export` endpoints.
- Parsers: plugin modules for each format implementing a common interface `parse_stream(stream) -> TableSchema`.
- Detection engine: pluggable implementation supporting JS (for client-side) and Python (for server-side) with the 3-pass approach (statistical, pattern, semantic).
- Processing: lightweight operations run synchronously for small files; heavy ops dispatched to background worker (Celery/RQ) with progress updates via WebSocket.

## Upload Flow
1. User selects or drags file(s).
2. Frontend streams first N rows (e.g., 500) for preview using client-side parser where possible (CSV/Excel via `xlsx`), otherwise uploads a small sample to backend.
3. Frontend shows preview and inferred schema (column names, inferred types, sample values, missing %).
4. User can apply mapping templates, edit column types manually, or accept suggested mapping.
5. On accept, frontend posts full file (or file reference) to `/analyze` to compute recommendations and insights.

## Parser Interface (concept)
- `supports(filename, mimeType) -> bool`
- `probe(stream, n_rows=500) -> {rows, sample_bytes}`
- `parse(stream, options) -> pandas.DataFrame` (server-side) or JS array-of-objects (client-side)

## Detection Engine
- Implement 3 passes:
  - Pass1: Statistical sampling (first 100-500 rows)
  - Pass2: Pattern matching (regex for email, URL, currency, geopoints)
  - Pass3: Semantic (column name analysis, context, adjacent relationships)
- Provide confidence score per column and a suggested UI icon for overrides.

## Recommendation Engine
- Implement CompassQL-based enumerator/filter/rank pipeline.
- Allow domain-specific rule packs (finance, sales, inventory) to bias scores.

## API Endpoints (initial)
- `POST /upload/sample` — accept small sample for fast preview, returns inferred schema
- `POST /upload/full` — upload full file (or provide URI) for analysis (returns job id)
- `GET /analyze/{job_id}` — poll or via WebSocket for analysis results
- `POST /recommend` — accept table schema and return ranked visualizations
- `POST /export/pdf` — generate PDF report (background)

## UX Additions for Professional Use
- Column mapping templates and saved presets
- Schema audit trail & change history
- Manual overrides persisted per project
- Data quality scoring and suggested fixes (e.g., parse errors, mixed types)
- Privacy mode: client-side-only parsing and analysis (no upload)

## Deployment & Privacy
- Offer two modes: fully local (Electron/desktop or client-side web) and server-backed (hosted) for heavy processing.
- Data stored only temporarily in temp folders when server mode is used; option to disable cloud uploads.

## Next Implementation Steps
1. Create parser stubs and detection prototype (backend Python module)
2. Build frontend upload+preview components with client-side parsing for CSV/Excel
3. Wire sample endpoint `/upload/sample` and return schema info
4. Implement recommendation engine core and small rule pack
5. Add background processing for full analysis and export

## Notes
- Keep interfaces minimal and document them clearly to allow later replacement (e.g., migrate Flask -> FastAPI without changing frontend contract).
