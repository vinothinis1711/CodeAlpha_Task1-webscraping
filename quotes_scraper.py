import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import os

# ==========================================
# Configuration
# ==========================================

BASE_URL = "https://quotes.toscrape.com/page/{}/"
TOTAL_PAGES = 10

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/137.0 Safari/537.36"
    )
}

# ==========================================
# Start Timer
# ==========================================

start_time = time.time()

print("=" * 60)
print("         QUOTES TO SCRAPE WEB SCRAPER")
print("=" * 60)

quotes_data = []

session = requests.Session()

# ==========================================
# Scrape Pages
# ==========================================

for page in range(1, TOTAL_PAGES + 1):

    print(f"Scraping Page {page}/{TOTAL_PAGES}...")

    url = BASE_URL.format(page)

    try:
        response = session.get(url, headers=HEADERS, timeout=10)
        response.encoding = "utf-8"
        response.raise_for_status()

        soup = BeautifulSoup(response.text, "html.parser")

        quotes = soup.find_all("div", class_="quote")

        # Stop early if a page has no quotes (end of site reached)
        if not quotes:
            print(f"No quotes found on page {page}. Stopping.")
            break

        for quote in quotes:

            # Quote Text
            text = quote.find("span", class_="text").get_text(strip=True)

            # Author
            author = quote.find("small", class_="author").get_text(strip=True)

            # Author bio link
            author_link = (
                "https://quotes.toscrape.com"
                + quote.find("a")["href"]
            )

            # Tags
            tags = [
                tag.get_text(strip=True)
                for tag in quote.find_all("a", class_="tag")
            ]
            tags_str = ", ".join(tags)

            quotes_data.append({
                "Quote": text,
                "Author": author,
                "Author Link": author_link,
                "Tags": tags_str,
                "Tag Count": len(tags)
            })

    except requests.exceptions.RequestException as e:
        print(f"Error on Page {page}: {e}")

# ==========================================
# Create DataFrame
# ==========================================

df = pd.DataFrame(quotes_data)

# Remove duplicates
df.drop_duplicates(inplace=True)

# ==========================================
# Save Files
# ==========================================

csv_file = "quotes_dataset.csv"
excel_file = "quotes_dataset.xlsx"

df.to_csv(csv_file, index=False)

try:
    df.to_excel(excel_file, index=False)
    excel_created = True
except ImportError:
    excel_created = False
    print("\nopenpyxl is not installed.")
    print("Install it using:")
    print("pip install openpyxl")

# ==========================================
# Summary
# ==========================================

print("\n" + "=" * 60)
print("SCRAPING COMPLETED")
print("=" * 60)

print(f"Total Quotes Scraped : {len(df)}")
print(f"Unique Authors        : {df['Author'].nunique()}")

print("\nTop 5 Most Quoted Authors")
print(df["Author"].value_counts().head(5))

print("\nMost Common Tags")
all_tags = df["Tags"].str.split(", ").explode()
print(all_tags.value_counts().head(10))

execution_time = time.time() - start_time

print(f"\nExecution Time : {execution_time:.2f} seconds")

print("\nFiles Saved Successfully")
print(csv_file)

if excel_created:
    print(excel_file)

# ==========================================
# Automatically Open Files (Windows)
# ==========================================

print("\nOpening files...")

try:
    os.startfile(csv_file)
except Exception as e:
    print("Could not open CSV:", e)

if excel_created:
    try:
        os.startfile(excel_file)
    except Exception as e:
        print("Could not open Excel:", e)

print("\nProgram Finished Successfully.")