# Parts Quote Comparator

Compare parts costs across 2–4 supplier PDF quotes, side by side.  
**No API key. No AI calls. Pure Python.**

## Features
- Upload 2–4 supplier PDF quotes (any format)
- Extracts all parts lines automatically using `pdfplumber`
- Matches parts by part code first, then description similarity
- Side-by-side unit price comparison with ZAR totals
- Bold = cheapest · Faded = most expensive
- Live USD/ZAR rate conversion
- One-click Excel export

## Deploy to Streamlit Cloud

1. Push this folder to your GitHub repo
2. Go to [share.streamlit.io](https://share.streamlit.io) → New app
3. Select your repo, set **Main file path** to `app.py`
4. Click **Deploy** — no secrets needed

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Notes on PDF extraction

This app uses `pdfplumber` to extract text from PDFs. It works well on:
- Text-based PDFs (digitally generated invoices/quotes)
- Most standard supplier quote formats

It will **not** work on scanned/image PDFs. If a supplier sends a scanned PDF,
ask them for a digital copy or use an online OCR tool to convert it first.
