import time
import json
import random
import requests
from bs4 import BeautifulSoup

BASE_URL = "https://www.domain.com.au"
SEARCH_QUERY = "/rent/?suburb=sydney-nsw-2000"
MAX_PAGES = 5          # increase as needed
REQUEST_DELAY = (1, 3) # seconds, random range

HEADERS = {
    "User-Agent": "ListingScraper/1.0 (contact@example.com)",
    "Accept-Language": "en-US,en;q=0.9",
}

def fetch_page(page: int) -> str:
    url = f"{BASE_URL}{SEARCH_QUERY}&page={page}"
    resp = requests.get(url, headers=HEADERS, timeout=15)
    resp.raise_for_status()
    return resp.text

def parse_listings(html: str):
    soup = BeautifulSoup(html, "html.parser")
    cards = soup.select("[data-testid='listing-card']")
    for card in cards:
        link = card.find("a", href=True)
        price = card.find(attrs={"data-testid": "listing-details__price"})
        address = card.find(attrs={"data-testid": "listing-details__address"})
        beds = card.find(attrs={"data-testid": "property-features-text-container"} )
        yield {
            "url": BASE_URL + link["href"] if link else None,
            "price": price.get_text(strip=True) if price else None,
            "address": address.get_text(strip=True) if address else None,
            "beds_baths_parking": beds.get_text(" ", strip=True) if beds else None,
        }

def main():
    results = []
    for page in range(1, MAX_PAGES + 1):
        html = fetch_page(page)
        results.extend(parse_listings(html))
        time.sleep(random.uniform(*REQUEST_DELAY))
    print(json.dumps(results, indent=2))

if __name__ == "__main__":
    main()
