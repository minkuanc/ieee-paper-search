# IEEE Paper Search

A Python desktop app to search IEEE Xplore for papers by keyword, browse results, and download PDFs organized by year.

## Features

- Enter 1–N keywords (3 by default, expandable)
- Searches IEEE Xplore for papers published in the **past 3 years**
- Results listed in descending order by year with checkboxes for selection
- Downloads selected PDFs into `<keyword_root>/<year>/` subfolders
- Generates a `papers.xlsx` summary file (deduped by DOI)

## Requirements

- Python 3.9+
- Google Chrome installed

## Setup

```bash
pip install -r requirements.txt
```

## Usage

```bash
python app.py
```

1. Enter keywords and click **Search**
2. Check the papers you want
3. Click **Download** → choose a parent folder
4. PDFs are saved to `<parent>/<keyword1_keyword2_...>/<year>/Full Title.pdf`
5. `papers.xlsx` is created in the root folder

> **Note:** On first download, a Chrome window will open. If IEEE Xplore prompts for login, sign in with your institutional credentials — the session is saved automatically for future runs.
