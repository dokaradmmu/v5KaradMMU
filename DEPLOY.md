# Deploying on Streamlit Community Cloud
1. Create a GitHub repository (private is fine) and upload the contents of this folder so that `app.py` is at the repo root.
2. At share.streamlit.io choose "New app", pick the repository, branch `main`, main file `app.py`. Name/URL: KaradMMU.
3. Deploy. Python dependencies come from `requirements.txt`.
Notes
- The server's disk is reset on restart, so nothing is kept between runs. That is why the Master is uploaded each time and the template and logo live in `assets/`.
- Uploaded data is held in a temporary folder for the session only.
- Free-tier memory is limited; the comparative report takes about a minute.
- To keep the app private, set the app to private in Streamlit settings and invite viewers by email.
