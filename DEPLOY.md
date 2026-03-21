# Deploy to Streamlit Community Cloud

## Quick deploy

1. Go to **[share.streamlit.io](https://share.streamlit.io)**
2. Sign in with GitHub
3. Click **"New app"**
4. Configure:
   - **Repository:** `kpassiramat77/Excel-Model-Analyzer`
   - **Branch:** `feature/business-redesign` (or `main` after merge)
   - **Main file path:** `app.py`
5. Click **"Advanced settings"** and add secret:
   - **OPENAI_API_KEY** = your OpenAI API key (required for LLM features)
6. Click **"Deploy"**

## Secrets

| Secret            | Required | Description                          |
|-------------------|----------|--------------------------------------|
| `OPENAI_API_KEY`  | Yes      | OpenAI API key for summaries, narratives, and chat |

## Dependencies

- `requirements.txt` – Python packages
- `packages.txt` – system packages (graphviz for flow diagrams)

## Notes

- First deploy may take 2–3 minutes
- If the app shows "API key not configured", add `OPENAI_API_KEY` in app settings → Secrets
