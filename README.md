# Dr. Will's Excel Dates Fix

A simple web app to fix mixed date formats in Excel files. Automatically detects and fixes dates that are:
- Stored as text strings
- Incorrectly interpreted as dd/mm instead of mm/dd

## Features

- Upload .xlsx files
- Auto-detect the date column (or specify manually)
- Download fixed file with proper Excel date format

## Deploy on Render

### Option 1: Direct Deployment

1. Create a GitHub repository and push these files:
   - `app.py`
   - `requirements.txt`
   - `Dr. Will.jfif`

2. Go to [Render Dashboard](https://dashboard.render.com)

3. Click **New +** → **Web Service**

4. Connect your GitHub repository

5. Configure:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app`

6. Click **Create Web Service**

### Option 2: Deploy from CLI

```bash
pip install render-cli
render deploy --repo <your-github-repo-url>
```

## Local Development

```bash
pip install -r requirements.txt
python app.py
```

Then open http://localhost:5000

## Environment Variables

- `PORT`: Port to run on (default: 5000)

## Files

- `app.py` - Flask web application
- `fix_match_format.py` - CLI script for batch processing
- `inspect_dates.py` - Debug tool to inspect date values/formats
- `requirements.txt` - Python dependencies
- `Dr. Will.jfif` - Logo image (optional)

## CLI Usage

```bash
python fix_match_format.py <input_file.xlsx> [column]
```

Example:
```bash
python fix_match_format.py dates.xlsx A
```

## Debug Tool

To inspect date values and formats in a file:
```bash
python inspect_dates.py <input_file.xlsx> [column]
```
