"""

WSJ Exclusive Articles Scraper - Final Version
"""

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager
import openpyxl
from openpyxl.styles import Font, Alignment
from datetime import datetime
import time
import re


def scrape_wsj_exclusives():
    """Scrape WSJ Exclusives section."""

    print("Setting up Chrome...")

    chrome_options = Options()
    chrome_options.add_argument("--window-size=1920,1080")
    chrome_options.add_argument("--disable-blink-features=AutomationControlled")
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)
    chrome_options.add_argument("user-agent=Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")

    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=chrome_options)

        driver.execute_cdp_cmd('Page.addScriptToEvaluateOnNewDocument', {
            'source': '''
                Object.defineProperty(navigator, 'webdriver', { get: () => undefined })
            '''
        })

        print("Loading WSJ Exclusives section...")
        driver.get("https://www.wsj.com/exclusives")

        print("Waiting for page to load...")
        time.sleep(8)

        # Scroll extensively to load all content
        print("Scrolling to load all articles...")
        for i in range(10):
            driver.execute_script(f"window.scrollTo(0, {500 * (i+1)});")
            time.sleep(1)

        # Scroll back up
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(2)

        # Find all article links with titles
        all_links = driver.find_elements(By.TAG_NAME, "a")

        seen_urls = set()
        article_data = []

        for link in all_links:
            try:
                href = link.get_attribute("href") or ""
                title = link.text.strip()

                # Check if it's an article link
                if not any(x in href for x in ['/articles/', '/business/', '/tech/', '/politics/', '/economy/', '/world/', '/finance/']):
                    continue

                if not title or len(title) < 20:
                    continue
                if href in seen_urls:
                    continue
                if "@" in title or "wsj.com" in title.lower():
                    continue

                seen_urls.add(href)
                article_data.append({'url': href, 'title': title})
                print(f"  Found: {title[:55]}...")

            except:
                continue

        print(f"\nFound {len(article_data)} articles total. Fetching details...\n")

        exclusives = []

        # Visit each article for author and date
        for i, article in enumerate(article_data):
            try:
                print(f"  [{i+1}/{len(article_data)}] {article['title'][:50]}...")
                driver.get(article['url'])
                time.sleep(3)

                author = "N/A"
                date = datetime.now().strftime("%Y-%m-%d")

                # Get page source for regex search
                page_source = driver.page_source

                # Find author via multiple methods
                author_patterns = [
                    r'<a[^>]*class="[^"]*author[^"]*"[^>]*>([^<]+)</a>',
                    r'"author"[^}]*"name"\s*:\s*"([^"]+)"',
                    r'<span[^>]*class="[^"]*author[^"]*"[^>]*>([^<]+)</span>',
                    r'By ([A-Z][a-z]+ [A-Z][a-z]+(?:\s+and\s+[A-Z][a-z]+ [A-Z][a-z]+)?)',
                ]

                for pattern in author_patterns:
                    match = re.search(pattern, page_source, re.I)
                    if match:
                        a = match.group(1).strip()
                        if a and 3 < len(a) < 80:
                            author = a
                            break

                # Selenium fallback for author
                if author == "N/A":
                    for sel in ["[class*='author-name']", "[class*='AuthorName']", "[data-testid='author-name']"]:
                        try:
                            elem = driver.find_element(By.CSS_SELECTOR, sel)
                            text = elem.text.strip()
                            if text and 3 < len(text) < 80:
                                author = text
                                break
                        except:
                            pass

                # Find date
                date_patterns = [
                    r'"datePublished"\s*:\s*"([^"]+)"',
                    r'datetime="(\d{4}-\d{2}-\d{2})',
                ]

                for pattern in date_patterns:
                    match = re.search(pattern, page_source)
                    if match:
                        d = match.group(1)
                        date = d.split('T')[0] if 'T' in d else d
                        break

                exclusives.append({
                    'date': date,
                    'title': article['title'],
                    'author': author
                })

            except Exception as e:
                exclusives.append({
                    'date': datetime.now().strftime("%Y-%m-%d"),
                    'title': article['title'],
                    'author': "N/A"
                })

        driver.quit()
        return exclusives

    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        return []


def save_to_excel(data, filename='wsj_exclusives.xlsx'):
    """Save to Excel."""

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "WSJ Exclusives"

    for col, header in enumerate(['Date', 'Title', 'Author'], 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, size=12)
        cell.alignment = Alignment(horizontal='center')

    for row_num, article in enumerate(data, 2):
        ws.cell(row=row_num, column=1, value=article['date'])
        ws.cell(row=row_num, column=2, value=article['title'])
        ws.cell(row=row_num, column=3, value=article['author'])

    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 70
    ws.column_dimensions['C'].width = 30

    wb.save(filename)
    print(f"\nExcel file saved: {filename}")


def main():
    print("=" * 60)
    print("WSJ Exclusives Scraper")
    print("=" * 60 + "\n")

    exclusives = scrape_wsj_exclusives()

    if exclusives:
        print(f"\n{'='*60}")
        print(f"SUCCESS! Found {len(exclusives)} exclusive articles:\n")
        for i, e in enumerate(exclusives, 1):
            print(f"{i}. {e['title']}")
            print(f"   Date: {e['date']} | Author: {e['author']}\n")

        save_to_excel(exclusives)
    else:
        print("No articles found.")

    print("\nDone!")


if __name__ == "__main__":
    main()
