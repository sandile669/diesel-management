# Diesel Management System Updater
Use Python 3.12 or 3.13 (recommended for dependency compatibility). In Windows Command Prompt, open this folder and run:

    py -3.12 -m venv .venv
    .venv\Scripts\activate
    python -m pip install -r requirements.txt
    python -m streamlit run app.py

The supplied key is preconfigured in gemini_key.txt and masked in the sidebar. Keep this file private; do not share this ZIP or upload it to GitHub. Rotate the exposed key at https://aistudio.google.com/apikey and replace the contents of gemini_key.txt. GEMINI_API_KEY environment variable takes precedence. The default model is gemini-3.5-flash-lite. Select a model available to your account if the default is unavailable. If needed, run python -m pip install --upgrade google-genai. Two API calls per PDF are used; quotas and charges depend on your Google account. Upload the latest workbook and PDF(s), confirm fuel unit and entry type, then click Extract and update workbook. Download the new workbook and use it for the next import. Original file is not overwritten. Open in Excel to recalculate formulas. Possible duplicates and disagreements are appended with comments rather than silently discarded. The first extraction is the primary source; the second is a check, not a guarantee of completeness. Fully crossed-out rows are excluded. The workbook's preformatted 10,000-row capacity is respected. Driver company, litres and entry check formulas are retained. Reported litres override meter-derived litres only when readings are incomplete or differ by more than 0.1 L. Mixed fuel units or entry types require correction in Excel or separate batches. Never commit API keys to GitHub. PDFs are transmitted to Google; ensure permission to process driver information.

Dates are parsed strictly day-first for DD/MM/YY and DD/MM/YYYY, or as ISO YYYY-MM-DD. Two-digit years map to 2000–2099. Invalid dates are flagged, not guessed. Filename dates are checked when available. Existing Excel date formatting is preserved.
