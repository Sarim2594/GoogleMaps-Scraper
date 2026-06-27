# Google Maps Business Scraper

A merged Python scraper that searches Google Maps for businesses by category, state, city, and country. It saves intermediate JSON results and exports final data to Excel or CSV.

## Files

- `main.py` — merged scraper and converter script
- `locations.txt` — one location per line, used in each Google Maps search
- `categories.txt` — one category per line, used in each Google Maps search
- `cookies.json` — optional cookies file for Google Maps session reuse
- `businesses_output.json` — saved results during scraping
- `businesses_output.xlsx` — final Excel export
- `businesses_output.csv` — final CSV export

## Setup

1. Install dependencies:
   - `pandas`
   - `playwright`
   - `xlsxwriter`

   Example:
   ```powershell
   pip install pandas playwright xlsxwriter
   playwright install chromium
   ```

2. Prepare the input text files:
   - `locations.txt` should contain one location per line, for example `New York, NY` or `Paris, France`
   - `categories.txt` should contain one search category per line, for example `coffee shop` or `lawyer`
   - Example `locations.txt`:
     ```text
     New York, NY
     Los Angeles, CA
     Toronto, Canada
     ```
   - Example `categories.txt`:
     ```text
     coffee shop
     dentist
     real estate
     ```

3. Optional: add `cookies.json`
   - If provided, the script will try to load cookies and reuse the Google Maps session
   - If the file exists but is empty or malformed, the script prints the problem and explains how to create a valid `cookies.json`
   - `cookies.json` should contain a valid JSON array of browser cookies

## Running the script

### Default usage

```powershell
python main.py
```

This uses:
- `locations.txt` for location queries
- `categories.txt` for category queries
- `businesses_output.json` as the intermediate progress file
- `businesses_output.xlsx` or `businesses_output.csv` as the final export

### Export to CSV instead of Excel

```powershell
python main.py --format csv
```

### Notes

- Each combination of location and category is searched on Google Maps.
- The results are saved to `businesses_output.json` during scraping.
- Final export is written to `businesses_output.xlsx` or `businesses_output.csv`.

## Output

The script saves two kinds of output:

1. Intermediate JSON progress file:
   - `businesses_output.json`
   - Updated after each scraped business

2. Final export:
   - `businesses_output.xlsx` or `businesses_output.csv`
   - Contains cleaned, deduplicated business records

Each record includes fields such as:
- `store_name`
- `description`
- `address`
- `phone`
- `website`
- `review_score`
- `review_count`
- `search_location`
- `search_category`

## Notes

- The script uses Playwright to navigate Google Maps, so a browser install is required.
- If no `cookies.json` exists, the scraper will proceed without cookies.
- If you want to scrape outside the USA, provide a custom `--country` and `--state-city-file`.

## Troubleshooting

- If the browser cannot load results, verify your network access and that Google Maps is reachable.
- If `cookies.json` exists but fails to load, check its JSON format and regenerate it from a signed-in browser session.
- For any file path changes, pass the correct `--state-city-file` path.
