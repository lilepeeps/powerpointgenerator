# PowerPoint Title Replacer

A simple Streamlit web app to quickly replace titles and placeholder text in PowerPoint (.pptx) templates. Upload your template, review all detected text, and provide replacements for any titles or full-text placeholders. Download your customized deck in seconds!

## Features
- Upload a PowerPoint (.pptx) template
- See all unique text items (titles, placeholders, table cells)
- Edit and replace text directly in the browser
- Download the updated PowerPoint file
- Supports grouped shapes and tables
- Exact-match replacements (entire text frame)

## Usage
1. Run the app:
   ```
   streamlit run app.py
   ```
2. Open the browser link shown in the terminal (usually http://localhost:8501)
3. Upload your PowerPoint template
4. Edit the detected text and provide replacements
5. Download your customized .pptx file

## Requirements
- Python 3.8+
- streamlit
- python-pptx
- pandas

Install dependencies:
```
pip install -r requirements.txt
```

## License
MIT
