# School Data Scraper

A Python script to collect school information from public websites and save it to an Excel file.

## What it does

- Scrapes data from The Brearley School and Trinity School websites
- Saves collected data to an Excel file with two sheets:
  - **School Data** – all collected information
  - **Missing Data Report** – fields that couldn't be found

## Requirements

- Python 3.8 or above
- pip

## Setup

1. Clone this repository:
```
git clone <your-repo-url>
cd school_scraper
```

2. Install dependencies:
```
pip install -r requirements.txt
```

## How to Run

```
python scraper.py
```

After running, you will see a file called `school_data_output.xlsx` in the same folder.

## Output

| File | Description |
|------|-------------|
| `school_data_output.xlsx` | Final spreadsheet with all school data |
| `scraper.log` | Log file showing what happened during the run |

## Notes

- The script waits a few seconds between requests to avoid overloading websites
- If a website is down, the script uses verified fallback data
- All data is sourced from official school websites and publicly available information
