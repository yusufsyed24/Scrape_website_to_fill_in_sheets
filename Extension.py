import pandas as pd
import requests
from bs4 import BeautifulSoup
import re
import time
from urllib.parse import urlparse
import random
from fake_useragent import UserAgent
import logging
from datetime import datetime
import openpyxl

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class WebsitePhoneExtractor:
    def __init__(self, excel_path, output_path=None):
        """
        Initialize the phone extractor

        Args:
            excel_path (str): Path to input Excel file
            output_path (str): Path for output Excel file
        """
        self.excel_path = excel_path
        self.output_path = output_path or excel_path.replace('.xlsx', '_updated.xlsx')
        self.df = None
        self.ua = UserAgent()
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': self.ua.random,
            'Accept-Language': 'en-US,en;q=0.9',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Encoding': 'gzip, deflate, br',
            'DNT': '1',
            'Connection': 'keep-alive',
            'Upgrade-Insecure-Requests': '1'
        })

        # UAE phone regex patterns
        self.phone_patterns = [
            r'\+971\s?\d{1,3}[-\s]?\d{3}[-\s]?\d{4}',  # +971 format
            r'0\d{1,3}[-\s]?\d{3}[-\s]?\d{4}',  # 0XXX format
            r'\d{3}[-\s]?\d{3}[-\s]?\d{4}',  # XXX-XXX-XXXX
            r'\(\d{3}\)[-\s]?\d{3}[-\s]?\d{4}',  # (XXX) XXX-XXXX
            r'\d{2}[-\s]?\d{3}[-\s]?\d{4}',  # XX-XXX-XXXX
            r'00971\d{1,3}[-\s]?\d{3}[-\s]?\d{4}',  # 00971 format
        ]

        # Common phone keywords to search for
        self.phone_keywords = [
            'tel:', 'phone', 'contact', 'call us', 'telephone',
            'اتصل بنا', 'هاتف',  # Arabic keywords
            'call', 'reach us', 'get in touch'
        ]

    def load_data(self):
        """Load Excel file into DataFrame"""
        try:
            self.df = pd.read_excel(self.excel_path)
            logger.info(f"Loaded {len(self.df)} records from {self.excel_path}")

            # Ensure required columns exist
            required_cols = ['Company Name', 'Website']
            for col in required_cols:
                if col not in self.df.columns:
                    raise ValueError(f"Column '{col}' not found in Excel file")

            # Create Phone Number column if it doesn't exist
            if 'Phone Number' not in self.df.columns:
                self.df['Phone Number'] = ''
                self.df['Phone Source'] = ''
                self.df['Last Scraped'] = ''

            return True
        except Exception as e:
            logger.error(f"Error loading Excel file: {e}")
            return False

    def normalize_url(self, url):
        """Normalize URL to ensure it's valid"""
        if pd.isna(url) or str(url).strip() == '':
            return None

        url = str(url).strip()

        # Add http:// if no protocol specified
        if not url.startswith(('http://', 'https://')):
            url = 'https://' + url

        # Remove trailing slashes
        url = url.rstrip('/')

        return url

    def extract_phone_from_html(self, html_content):
        """Extract phone numbers from HTML content"""
        phones_found = []

        # Try to find phone numbers in the HTML
        soup = BeautifulSoup(html_content, 'html.parser')

        # Remove script and style tags
        for script in soup(["script", "style"]):
            script.decompose()

        # Get all text
        text = soup.get_text()

        # Look for phone numbers in the entire text
        for pattern in self.phone_patterns:
            matches = re.findall(pattern, text)
            phones_found.extend(matches)

        # Look in meta tags
        meta_tags = soup.find_all('meta')
        for tag in meta_tags:
            content = tag.get('content', '')
            if any(keyword in content.lower() for keyword in self.phone_keywords):
                for pattern in self.phone_patterns:
                    matches = re.findall(pattern, content)
                    phones_found.extend(matches)

        # Look in specific elements that might contain phone numbers
        phone_elements = soup.find_all(['a', 'span', 'div', 'p'],
                                       string=re.compile(r'\+?\d+[-\s]?\d+[-\s]?\d+'))

        for element in phone_elements:
            element_text = element.get_text()
            for pattern in self.phone_patterns:
                matches = re.findall(pattern, element_text)
                phones_found.extend(matches)

        # Look for tel: links
        tel_links = soup.find_all('a', href=re.compile(r'tel:'))
        for link in tel_links:
            href = link.get('href', '')
            phone_match = re.search(r'tel:([\+\d\s\-\(\)]+)', href)
            if phone_match:
                phones_found.append(phone_match.group(1))

        # Remove duplicates and clean up
        unique_phones = list(set(phones_found))
        cleaned_phones = []

        for phone in unique_phones:
            # Clean the phone number
            phone = re.sub(r'[^\d\+]', '', phone)

            # Format UAE numbers properly
            if phone.startswith('00971'):
                phone = '+971' + phone[5:]
            elif phone.startswith('0') and len(phone) >= 9:
                phone = '+971' + phone[1:]

            # Validate it's a reasonable length
            if 9 <= len(phone.replace('+', '')) <= 12:
                cleaned_phones.append(phone)

        return list(set(cleaned_phones))[:3]  # Return max 3 unique numbers

    def scrape_website(self, url):
        """Scrape a single website for phone numbers"""
        try:
            # Normalize URL
            normalized_url = self.normalize_url(url)
            if not normalized_url:
                return None, "Invalid URL"

            logger.info(f"Scraping: {normalized_url}")

            # Add delay to be polite
            time.sleep(random.uniform(1, 3))

            # Try to get the webpage
            response = self.session.get(normalized_url, timeout=10)
            response.raise_for_status()

            # Check if content is HTML
            if 'text/html' not in response.headers.get('Content-Type', ''):
                return None, "Not HTML content"

            # Extract phone numbers
            phones = self.extract_phone_from_html(response.text)

            if phones:
                return '; '.join(phones), "Website"
            else:
                return None, "No phone found"

        except requests.exceptions.RequestException as e:
            logger.warning(f"Request failed for {url}: {e}")
            return None, f"Request error: {str(e)}"
        except Exception as e:
            logger.error(f"Error scraping {url}: {e}")
            return None, f"Error: {str(e)}"

    def process_companies(self, start_row=0, end_row=None, skip_existing=True):
        """Process companies and extract phone numbers"""
        if self.df is None:
            logger.error("Data not loaded. Call load_data() first.")
            return False

        if end_row is None:
            end_row = len(self.df)

        total = end_row - start_row
        processed = 0
        updated = 0

        logger.info(f"Processing rows {start_row} to {end_row} (total: {total})")

        for idx in range(start_row, min(end_row, len(self.df))):
            processed += 1

            # Skip if phone already exists and skip_existing is True
            current_phone = str(self.df.at[idx, 'Phone Number'])
            if skip_existing and current_phone and current_phone.lower() not in ['nan', 'none', '']:
                continue

            website = self.df.at[idx, 'Website']

            if pd.isna(website) or str(website).strip() == '':
                self.df.at[idx, 'Phone Source'] = 'No website'
                continue

            # Scrape the website
            phone, source = self.scrape_website(website)

            if phone:
                self.df.at[idx, 'Phone Number'] = phone
                updated += 1

            self.df.at[idx, 'Phone Source'] = source
            self.df.at[idx, 'Last Scraped'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

            # Progress update every 10 rows
            if processed % 10 == 0:
                logger.info(f"Processed {processed}/{total} rows, updated {updated} phone numbers")

            # Save progress every 50 rows
            if processed % 50 == 0:
                self.save_progress()

        logger.info(f"Completed! Processed {processed} rows, updated {updated} phone numbers")
        return True

    def save_progress(self, filename=None):
        """Save current progress to Excel"""
        try:
            output_file = filename or self.output_path
            self.df.to_excel(output_file, index=False)
            logger.info(f"Progress saved to {output_file}")
            return True
        except Exception as e:
            logger.error(f"Error saving file: {e}")
            return False

    def generate_report(self):
        """Generate a summary report"""
        if self.df is None:
            return None

        total = len(self.df)
        with_phone = self.df['Phone Number'].notna() & (self.df['Phone Number'] != '')
        with_website = self.df['Website'].notna() & (self.df['Website'] != '')

        report = {
            'total_companies': total,
            'with_website': with_website.sum(),
            'with_phone': with_phone.sum(),
            'success_rate': (with_phone.sum() / with_website.sum() * 100) if with_website.sum() > 0 else 0,
            'phone_sources': self.df['Phone Source'].value_counts().to_dict()
        }

        return report


# Main execution function
def main():
    # Configuration
    INPUT_FILE = r"C:\Users\Yusuf\PycharmProjects\PythonProject1\Dubai_companies.xlsx"  # Update with your file path
    OUTPUT_FILE = r"C:\Users\Yusuf\PycharmProjects\PythonProject1\Dubai_companies_updated.xlsx"

    print("=" * 60)
    print("DUBAI COMPANY PHONE EXTRACTOR")
    print("=" * 60)

    # Initialize extractor
    extractor = WebsitePhoneExtractor(INPUT_FILE, OUTPUT_FILE)

    # Load data
    if not extractor.load_data():
        print("Failed to load Excel file. Please check the file path.")
        return

    print(f"\nLoaded {len(extractor.df)} companies from '{INPUT_FILE}'")

    # Ask user for processing range
    print("\nProcessing Options:")
    print("1. Process all companies")
    print("2. Process specific range")
    print("3. Only update empty phone numbers (skip existing)")

    choice = input("\nEnter choice (1-3): ").strip()

    if choice == '1':
        start = 0
        end = None
        skip = False
    elif choice == '2':
        start = int(input("Start row (0-based): "))
        end = int(input("End row: "))
        skip = False
    elif choice == '3':
        start = 0
        end = None
        skip = True
    else:
        print("Invalid choice. Processing all with skip existing.")
        start = 0
        end = None
        skip = True

    # Process companies
    print(f"\nStarting extraction...")
    extractor.process_companies(start_row=start, end_row=end, skip_existing=skip)

    # Save final results
    extractor.save_progress()

    # Generate report
    report = extractor.generate_report()
    if report:
        print("\n" + "=" * 60)
        print("EXTRACTION REPORT")
        print("=" * 60)
        print(f"Total companies: {report['total_companies']}")
        print(f"Companies with website: {report['with_website']}")
        print(f"Companies with phone number: {report['with_phone']}")
        print(f"Success rate: {report['success_rate']:.1f}%")
        print("\nPhone sources:")
        for source, count in report['phone_sources'].items():
            print(f"  {source}: {count}")

    print(f"\nResults saved to: {OUTPUT_FILE}")
    print("\nDone!")


if __name__ == "__main__":
    main()