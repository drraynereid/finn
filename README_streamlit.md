# Global CO2 Emissions Explorer

## Files
- `app.py` — Streamlit dashboard
- `EDGARv7.0_FT2021_fossil_CO2_booklet_2022.xlsx` — source workbook
- `requirements.txt` — Python dependencies

## Run locally
```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud
1. Upload `app.py`, `requirements.txt`, and the Excel workbook to a GitHub repo.
2. In Streamlit Community Cloud, create a new app from that repo.
3. Set the main file path to `app.py`.
4. After deployment, copy the public URL into your report.
