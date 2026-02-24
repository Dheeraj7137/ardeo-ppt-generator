# ARDEO PPT Generator (Streamlit Cloud)

## Deploy (Streamlit Community Cloud)
1. Create a GitHub repo
2. Upload:
   - app.py
   - generator.py
   - requirements.txt
3. Streamlit Cloud → New app → select repo → main file: app.py → Deploy

## Local run (optional)
```bash
pip install -r requirements.txt
streamlit run app.py
```

Notes:
- Uses PyMuPDF for PDF-to-image rendering (no Poppler needed), so it works on Streamlit Cloud.