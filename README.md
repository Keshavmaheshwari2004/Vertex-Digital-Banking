# Vertex Digital Banking

A demo banking application built with Python and Streamlit.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Upload this project folder to a GitHub repository.
2. Open https://share.streamlit.io/ and sign in with GitHub.
3. Select **Create app**, choose the repository and branch, and set the main file to `app.py`.
4. Select **Deploy**.

## Important demo and storage notes

- This is a demonstration application, not a real banking service.
- Do not enter real Aadhaar, PAN, bank credentials, PINs, or money.
- Streamlit Community Cloud local files may be lost after restarts or redeployments. Use a managed database for persistent account data before relying on it.
- Do not commit customer data, secrets, or generated account files to GitHub.
