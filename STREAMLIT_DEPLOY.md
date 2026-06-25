# Deploy to Streamlit Community Cloud

Quick steps to publish this app and get a public URL:

1. Push your repository to GitHub (public or private).

2. Ensure `requirements.txt` is present at the repo root (this project includes one).

3. Visit https://share.streamlit.io and sign in with GitHub.

4. Click "New app" → choose your repository, select the `main` branch, and set the main file to `streamlit_app.py`.

5. Click "Deploy". Streamlit will build the environment using `requirements.txt` and provide an HTTPS URL (e.g. `https://your-username-branch-name.streamlit.app`).

Notes and tips
- If your app needs secrets (API keys, SMTP credentials), add them under "Manage app" → "Secrets" in the Streamlit Cloud UI.
- For a stable URL across pushes, keep the app on a dedicated branch and avoid renaming the repo or main file.
- Streamlit Cloud runs apps publicly by default; do not upload sensitive data unless you secure access.

Alternative quick share (temporary):
- Use `ngrok http 8501` locally to create a temporary HTTPS tunnel to your running app. This is handy for demos but not for production.
