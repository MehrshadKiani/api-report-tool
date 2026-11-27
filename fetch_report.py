import requests
import pandas as pd

BASE_URL = "https://jsonplaceholder.typicode.com"
OUTPUT_FILE = "report.xlsx"


def fetch(endpoint):
    """Download JSON data from the API. Stop with a clear message on failure."""
    try:
        response = requests.get(f"{BASE_URL}/{endpoint}", timeout=15)
        response.raise_for_status()
        return response.json()
    except requests.exceptions.RequestException as error:
        print(f"Error: could not fetch '{endpoint}': {error}")
        raise SystemExit(1)


def autofit_columns(worksheet):
    """Set each column width based on its longest value."""
    for column in worksheet.columns:
        longest = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column)
        worksheet.column_dimensions[column[0].column_letter].width = longest + 3


def main():
    posts = pd.DataFrame(fetch("posts"))
    users = pd.DataFrame(fetch("users"))
    print(f"Posts: {len(posts)}, Users: {len(users)}")

    # Count posts and average title length per user
    posts["title_length"] = posts["title"].str.len()
    counts = (
        posts.groupby("userId")
        .agg(post_count=("id", "count"), avg_title_length=("title_length", "mean"))
        .round(1)
        .reset_index()
    )

    # Join with user info
    report = counts.merge(
        users[["id", "name", "email"]],
        left_on="userId",
        right_on="id",
    )
    report = report[["name", "email", "post_count", "avg_title_length"]]
    report = report.sort_values("avg_title_length", ascending=False)

    try:
        with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
            report.to_excel(writer, index=False, sheet_name="Report")
            autofit_columns(writer.sheets["Report"])
        print(f"Saved: {OUTPUT_FILE}")
    except PermissionError:
        print(f"Error: close '{OUTPUT_FILE}' in Excel and run again.")


if __name__ == "__main__":
    main()