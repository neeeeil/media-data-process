# Media Data Process

Upload an HGI material dashboard Excel file, generate standardized analysis sheets, preview summary metrics, and download the formatted `.xlsx` report.

## Features

- Per-channel spend top 10 materials: `各渠道花费Top10素材`
- Overall spend top 10 materials: `全渠道花费Top10素材`
- User-selected material production date range sheet
- Excel formatting and table styling
- `D3_ROAS >= 8%` material name highlighting
- `简单分析` and `处理说明` sheets
- Web UI for upload, processing summary, and report download
- Reusable Cursor skills under `skills/`

## Repository Layout

```text
backend/   FastAPI API and Excel processing logic
frontend/  React + Vite web UI
skills/    Reusable Cursor skills and CLI script
```

## Run Backend

```bash
cd backend
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn app.main:app --reload --port 8000
```

## Run Frontend

```bash
cd frontend
npm install
npm run dev
```

Open the Vite URL and make sure the API base URL points to `http://localhost:8000`.

## API

### `POST /api/process`

Multipart form fields:

- `file`: `.xlsx` workbook
- `start_date`: `YYYY-MM-DD`
- `end_date`: `YYYY-MM-DD`

Returns a summary JSON payload and a `download_id`.

### `GET /api/download/{download_id}`

Downloads the processed workbook.

## Deploy On Render

This repo includes `render.yaml` for Render Blueprint deployment.

1. Connect GitHub to Render.
2. In Render, choose `New` -> `Blueprint`.
3. Select `neeeeil/media-data-process`.
4. Render will create:
   - `media-data-process-api`
   - `media-data-process-web`
5. After both services deploy, open:

```text
https://media-data-process-web.onrender.com
```

If Render changes the service URL, update:

- Backend `CORS_ORIGINS`
- Frontend `VITE_API_BASE_URL`

## Processing Rules

The processor expects a sheet with columns including:

- `media_source`
- `ad`
- `花费($)`
- `收入($)`
- `安装`
- `D3_ROAS`

Rows with empty `ad` or `ad=小计` are excluded. Material production date is extracted from the first `YYYYMMDD` found in `ad`.

## Skills

- `skills/hgi-material-excel-report`: Excel business processing rules.
- `skills/hgi-excel-web-ui`: UI, UX, visualization, and dashboard presentation rules.
