# Parts Quote Comparator

A Streamlit app that uses Claude to extract, match, and compare parts across multiple supplier PDF quotes — side by side with unit pricing.

## Features

- Upload 2–4 supplier PDF quotes in any format
- Claude automatically extracts every parts line item
- Parts are matched across suppliers (same part, different descriptions)
- Side-by-side unit price comparison with ZAR equivalents
- Bold = cheapest · Faded = most expensive
- Live USD/ZAR rate conversion
- One-click Excel export

## Local setup

```bash
pip install -r requirements.txt
streamlit run app.py
```

Enter your Anthropic API key in the sidebar when the app opens.

## Streamlit Cloud deployment (GitHub → Streamlit)

1. Push this folder to your GitHub repo
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Connect your repo, set **Main file path** to `app.py`
4. Under **Advanced settings → Secrets**, add:

```toml
ANTHROPIC_API_KEY = "sk-ant-..."
```

5. Deploy — done.

> **Note:** If you add the secret above, you can remove the API key input from the sidebar by reading it with `st.secrets["ANTHROPIC_API_KEY"]` instead of `st.session_state.api_key`. The current setup supports both: type it in the sidebar each session, or hardcode via secrets.

## File structure

```
quote_comparator/
├── app.py            # Main Streamlit app
├── requirements.txt  # Python dependencies
└── README.md
```
