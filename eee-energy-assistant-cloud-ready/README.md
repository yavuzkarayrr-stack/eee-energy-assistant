# EEE Laboratory Energy Anomaly & Cost Assistant (URL LAB)

Read-only, schedule-aware electricity monitoring and zero-PII reservation bridge for **B-Block Lab-101**.

## Quick Start (Local)
```bash
pip install -r requirements.txt
python bridge_server.py
```
Open `http://localhost:8000/` in any browser.

## Live Cloud Deployment (Render / Railway)
1. Push this repository to GitHub (`.gitignore` automatically excludes any raw PII `.xlsx` files; only synthetic `data/b_block_lab_hourly.csv` and `data/sample_url_reservation_anon.xlsx` are included).
2. Create a **New Web Service** on **Render** (`render.com`) or **Railway** (`railway.app`) connected to the repo:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `python bridge_server.py --no-browser`
3. Once deployed, share the generated `https://...` URL.

## Privacy & Safety Rules
- **Read-Only:** Monitoring and cost estimation only; zero physical breaker/device control.
- **Zero PII:** Student names are never exposed; reservation workbooks are anonymized into `"0"`/`"1"` or public event labels.
- **Simulated Benches:** Per-bench figures (`Bench 1–8`) are simulated estimates from aggregate bench-equipment sub-meters.
