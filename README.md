# Ask Your Excel

Production deployment package for the Ask Your Excel Streamlit application.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Required secrets
Set `GEMINI_API_KEY` as a deployment secret. `YOUTUBE_API_KEY` is optional.
Never commit `.env` or `.streamlit/secrets.toml`.

## Streamlit deployment
Use `app.py` as the main file and add the secrets in the hosting provider's Secrets settings.
