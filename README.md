# Diesel Management System Updater
Use Python 3.12 or 3.13 (recommended for dependency compatibility). In Windows Command Prompt, open this folder and run:

    py -3.12 -m venv .venv
    .venv\Scripts\activate
    python -m pip install -r requirements.txt
    python -m streamlit run app.py

Create a Gemini API key at https://aistudio.google.com/apikey and paste it in the sidebar. Select a model available to your account if the default is unavailable. Two API calls per PDF are used; quotas and charges depend on your Google account. Upload the latest workbook and PDF(s), confirm fuel unit and entry type, then click Extract and update workbook. Download the new workbook and use it for the next import. Original file is not overwritten. Open in Excel to recalculate formulas. Possible duplicates and disagreements are appended with comments rather than silently discarded. The first extraction is the primary source; the second is a check, not a guarantee of completeness. Fully crossed-out rows are excluded. The workbook's preformatted 10,000-row capacity is respected. Driver company, litres and entry check formulas are retained. Reported litres override meter-derived litres only when readings are incomplete or differ by more than 0.1 L. Mixed fuel units or entry types require correction in Excel or separate batches. Never commit API keys to GitHub. PDFs are transmitted to Google; ensure permission to process driver information.
