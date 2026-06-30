# CLIENT Report Tool

Streamlit app with two pages:

| Page | Purpose |
|---|---|
| **📊 Monthly Report** | Upload ASO + Insured claim xlsx files → generates the monthly pivot report |
| **🔄 Reconcile** | Upload Old + New weekly raw exports → generates a week-on-week reconciliation report |

## Running locally (Docker)

```bash
docker compose up --build
```

Open `http://localhost:8501`.

## Production

Deployed via Portainer pulling from the Gitea repo. Any `git push` to `main` triggers a redeploy.

## Environment variables (set in Portainer stack UI)

| Variable | Description |
|---|---|
| `METABASE_URL` | Metabase base URL (reserved for future Metabase fetch feature) |
| `METABASE_USERNAME` | Metabase login (reserved) |
| `METABASE_PASSWORD` | Metabase password (reserved) |

No env vars are required for the current upload-only workflow.

## File structure

```
app.py              — Monthly Report (Streamlit entrypoint)
pages/
  1_🔄_Reconcile.py — Reconcile page
monthly_pivot.py       — Monthly report logic
reconcile.py        — Reconcile logic
metabase_client.py  — Metabase API helpers (future use)
metabase_report.py  — Metabase report download (future use)
config.yaml         — Metabase config (future use)
```
