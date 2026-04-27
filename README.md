# KPMG Tender Intelligence Dashboard

## Files in this folder
| File | Purpose |
|------|---------|
| `kpmg_dashboard.py` | Main Streamlit app (cloud-ready) |
| `requirements.txt` | Python packages |
| `packages.txt` | System packages (Chromium for Selenium) |
| `State_Tenders_Weblinks.xlsx` | Your Excel portal list (add this yourself) |

---

## How to Deploy on Streamlit Cloud

### Step 1 — GitHub
1. Create a GitHub account at https://github.com
2. Create a new repository called `kpmg-tender-dashboard`
3. Upload ALL files from this folder including your Excel file

### Step 2 — Deploy
1. Go to https://share.streamlit.io
2. Sign in with GitHub
3. Click "New app"
4. Select your repo: `kpmg-tender-dashboard`
5. Main file: `kpmg_dashboard.py`
6. Click Deploy

### Step 3 — Access
You'll get a permanent URL like:
`https://kpmg-tender-dashboard-xxxx.streamlit.app`

Open this on any phone, any network, anywhere!

---

## Local Run (on your PC)
```bash
pip install -r requirements.txt
streamlit run kpmg_dashboard.py
```
