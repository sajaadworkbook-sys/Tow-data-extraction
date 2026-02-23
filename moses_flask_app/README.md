# MOSES Flask Front-end

This is a small Flask web app that wraps your existing `Moses_Text_ext.py`.

## What it does
- Web page to upload a MOSES `.txt` report
- Enter `Shear Area (m²)` and `Towing Ballast Threshold (% Full)`
- Click **Generate Excel** → downloads a single `.xlsx`

## Run

### 1) Install dependencies
```bash
pip install -r requirements.txt
```

### 2) Start the server
```bash
python app.py
```

### 3) Open in your browser
http://127.0.0.1:5000

## Notes
- The app uses a temporary folder per request and deletes it after the download.
- If you modify `Moses_Text_ext.py`, restart the Flask app.
