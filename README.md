# API Report Tool

A Python script that downloads data from a public REST API, combines it with pandas, and saves a clean Excel report.

## What it does

- Fetches posts and users from the JSONPlaceholder test API
- Counts posts and calculates the average title length per user
- Joins the results with user names and emails
- Saves a formatted Excel report (`report.xlsx`) with auto-fitted columns
- Shows clear error messages if the network request fails or the file is open in Excel

## Requirements

- Python 3.9+
- requests
- pandas
- openpyxl

## How to use

1. Install the libraries:

   ```
   pip install -r requirements.txt
   ```

2. Run:

   ```
   python fetch_report.py
   ```

3. Open `report.xlsx`.

## Notes

The API used here (https://jsonplaceholder.typicode.com) returns fake test data, so this project is a demonstration of the workflow: fetch, clean, summarize, export. The same structure works for any JSON API.