"""
TruckerBoerse Job Scraper - TEST VERSION
Tests the scraper on first 2 pages only
"""

import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException, StaleElementReferenceException
import time
import random
import logging
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
import re

# Set up logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('scraper_test.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class TruckerBoerseScraper:
    def __init__(self, total_pages=2, headless=False, max_retries=5):
    
        self.total_pages = total_pages
        self.base_url = "https://www.truckerboerse.net/index.php"
        self.all_jobs_data = []
        self.failed_jobs = []
        self.max_retries = max_retries
        
        # Initialize Chrome driver with proper encoding support
        options = uc.ChromeOptions()
        if headless:
            options.add_argument('--headless=new')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_argument('--window-size=1920,1080')
        options.add_argument('--lang=de-DE')
        options.add_argument('--accept-lang=de-DE,de;q=0.9')
        
        # User agent
        options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
        
        self.driver = uc.Chrome(options=options,version_main=144)
        self.wait = WebDriverWait(self.driver, 20)
        
        logger.info(f"TEST Scraper initialized. Will scrape {total_pages} pages (0 to {total_pages-1})")
    
    def random_delay(self, min_seconds=1, max_seconds=3):
        """Add random delay to mimic human behavior"""
        time.sleep(random.uniform(min_seconds, max_seconds))
    
    def check_for_resource_limit_error(self):
        """
        Check if the page shows a resource limit error
        
        Returns:
            bool: True if resource limit error is detected
        """
        try:
            page_text = self.driver.find_element(By.TAG_NAME, "body").text
            error_phrases = [
                "Resource Limit Is Reached",
                "resource limit",
                "temporarily unable to service your request",
                "exceeded resource limit"
            ]
            
            for phrase in error_phrases:
                if phrase.lower() in page_text.lower():
                    logger.warning(f"⚠️ Resource limit error detected: '{phrase}'")
                    return True
            
            return False
        except Exception as e:
            logger.debug(f"Error checking for resource limit: {e}")
            return False
    
    def load_page_with_retry(self, url, retry_count=0):
        """
        Load a page with automatic retry if resource limit is reached
        
        Args:
            url: URL to load
            retry_count: Current retry attempt number
            
        Returns:
            bool: True if page loaded successfully, False if max retries exceeded
        """
        if retry_count >= self.max_retries:
            logger.error(f"❌ Max retries ({self.max_retries}) exceeded for URL: {url}")
            return False
        
        try:
            self.driver.get(url)
            self.random_delay(2, 4)
            
            # Check for resource limit error
            if self.check_for_resource_limit_error():
                wait_time = (retry_count + 1) * 10  # Exponential backoff
                logger.warning(f"⏳ Resource limit reached. Waiting {wait_time} seconds before retry {retry_count + 1}/{self.max_retries}...")
                time.sleep(wait_time)
                
                # Retry loading the page
                logger.info(f"🔄 Retrying page load (attempt {retry_count + 2})...")
                return self.load_page_with_retry(url, retry_count + 1)
            
            logger.info(f"✅ Page loaded successfully: {url}")
            return True
            
        except Exception as e:
            logger.error(f"❌ Error loading page {url}: {e}")
            
            # Wait and retry
            wait_time = (retry_count + 1) * 5
            logger.info(f"⏳ Waiting {wait_time} seconds before retry...")
            time.sleep(wait_time)
            
            return self.load_page_with_retry(url, retry_count + 1)
    
    def get_page_url(self, page_number):
        """
        Construct URL for a specific page
        Page 0: page=0
        Page 1: page=20
        Page 2: page=40
        etc.
        """
        page_param = page_number * 20
        return f"{self.base_url}?page={page_param}&js=&kat=lkw&stellenangebote_kraftfahrer="
    
    def extract_job_links_from_page(self, page_number):
        """
        Extract all job listing links from a given page using exact selectors
        
        Args:
            page_number: Page number to scrape (0-based)
            
        Returns:
            List of tuples: [(job_url, job_title), ...]
        """
        url = self.get_page_url(page_number)
        logger.info(f"📄 Navigating to page {page_number}: {url}")
        
        # Load page with retry logic
        if not self.load_page_with_retry(url):
            logger.error(f"❌ Failed to load page {page_number} after {self.max_retries} retries")
            return []
        
        try:
            # Wait for the conclusion div to load
            self.wait.until(EC.presence_of_element_located((By.ID, "conclusion")))
            
            job_links = []
            
            # Find the main div with id="conclusion"
            conclusion_div = self.driver.find_element(By.ID, "conclusion")
            
            # Find table with class="gesuch_table"
            gesuch_table = conclusion_div.find_element(By.CLASS_NAME, "gesuch_table")
            
            # Find tbody
            tbody = gesuch_table.find_element(By.TAG_NAME, "tbody")
            
            # Get all tr elements
            all_trs = tbody.find_elements(By.TAG_NAME, "tr")
            
            # Skip first tr (index 0), start from 2nd tr (index 1)
            job_trs = all_trs[1:]  # Skip the first row
            
            logger.info(f"📋 Found {len(job_trs)} job rows on page {page_number}")
            
            for tr in job_trs:
                try:
                    # Find span with class="detail"
                    detail_span = tr.find_element(By.CLASS_NAME, "detail")
                    
                    # Find <a> tag inside the span
                    link_element = detail_span.find_element(By.TAG_NAME, "a")
                    
                    # Get href and text
                    job_url = link_element.get_attribute('href')
                    job_title = link_element.text.strip()
                    
                    if job_url:
                        job_links.append((job_url, job_title))
                        
                except NoSuchElementException:
                    logger.debug(f"Could not find detail link in one of the rows")
                    continue
                except StaleElementReferenceException:
                    logger.debug(f"Stale element encountered, skipping")
                    continue
            
            logger.info(f"✅ Successfully extracted {len(job_links)} job links from page {page_number}")
            return job_links
            
        except TimeoutException:
            logger.error(f"❌ Timeout waiting for page {page_number} to load")
            return []
        except Exception as e:
            logger.error(f"❌ Error extracting job links from page {page_number}: {str(e)}")
            return []
    
    def extract_text_from_element(self, element):
        """Extract all text content from an element, preserving formatting"""
        try:
            return element.text.strip()
        except Exception:
            return ""
    
    def parse_arbeitgeber_data(self, text):
        """
        Parse Arbeitgeber text into structured fields
        
        Returns:
            dict with keys: company_name, address, homepage
        """
        data = {
            'company_name': '',
            'address': '',
            'homepage': ''
        }
        
        if not text:
            return data
        
        lines = [line.strip() for line in text.split('\n') if line.strip()]
        
        if not lines:
            return data
        
        # First line is typically company name
        data['company_name'] = lines[0]
        
        # Look for homepage (URL)
        for line in lines:
            if 'http' in line.lower() or 'www.' in line.lower() or '.de' in line.lower() or '.com' in line.lower():
                # Clean the homepage - remove "Homepage:" prefix if present
                homepage = line
                if ':' in homepage:
                    homepage = homepage.split(':', 1)[1].strip()
                data['homepage'] = homepage
                break
        
        # Everything else goes to address
        address_parts = []
        for line in lines[1:]:
            if line != data['homepage'] and data['homepage'] not in line:
                address_parts.append(line)
        
        data['address'] = ', '.join(address_parts) if address_parts else ''
        
        return data
    
    def parse_kontakt_data(self, text):
        """
        Parse Kontakt text into structured fields
        
        Returns:
            dict with keys: contact_person, telephone, email
        """
        data = {
            'contact_person': '',
            'telephone': '',
            'email': ''
        }
        
        if not text:
            return data
        
        lines = [line.strip() for line in text.split('\n') if line.strip()]
        
        if not lines:
            return data
        
        # First line is typically contact person name
        data['contact_person'] = lines[0]
        
        # Look for telephone
        for line in lines:
            if 'tel' in line.lower() or 'telefon' in line.lower() or re.search(r'\d{3,}', line):
                # Clean telephone - remove "Tel:", "Telefon:" prefix if present
                telephone = line
                if ':' in telephone and ('tel' in telephone.lower() or 'fon' in telephone.lower()):
                    telephone = telephone.split(':', 1)[1].strip()
                data['telephone'] = telephone
                break
        
        # Look for email
        for line in lines:
            if '@' in line or 'email' in line.lower() or 'e-mail' in line.lower():
                # Clean email - remove "Email:", "E-Mail:" prefix if present
                email = line
                if ':' in email and 'mail' in email.lower():
                    email = email.split(':', 1)[1].strip()
                data['email'] = email
                break
        
        return data
    
    def extract_arbeitgeber_kontakt_data(self):
        """
        Extract Arbeitgeber (3rd TR) and Kontakt (6th TR) using exact DOM path:
        body > center > table > tbody > tr > td[0] > table > tbody > tr > td > table > tbody > tr > td > table[3]
        
        Returns:
            Tuple: (arbeitgeber_dict, kontakt_dict, kontakt_link)
        """
        arbeitgeber_data = {
            'company_name': '',
            'address': '',
            'homepage': ''
        }
        kontakt_data = {
            'contact_person': '',
            'telephone': '',
            'email': ''
        }
        kontakt_link = ""
        
        try:
            logger.info("🔍 Following exact DOM path to find target table...")
            
            # Start from body
            body = self.driver.find_element(By.TAG_NAME, "body")
            
            # body > center
            center = body.find_element(By.TAG_NAME, "center")
            
            # center > table
            table1 = center.find_element(By.TAG_NAME, "table")
            
            # table > tbody
            tbody1 = table1.find_element(By.TAG_NAME, "tbody")
            
            # tbody > tr
            tr1 = tbody1.find_element(By.TAG_NAME, "tr")
            
            # tr > td (first one, index 0)
            tds_in_tr1 = tr1.find_elements(By.TAG_NAME, "td")
            if len(tds_in_tr1) < 1:
                logger.error("❌ Could not find first TD in first TR")
                return arbeitgeber_data, kontakt_data, kontakt_link
            
            first_td = tds_in_tr1[0]
            
            # first_td > table
            table2 = first_td.find_element(By.TAG_NAME, "table")
            
            # table2 > tbody
            tbody2 = table2.find_element(By.TAG_NAME, "tbody")
            
            # tbody2 > tr
            tr2 = tbody2.find_element(By.TAG_NAME, "tr")
            
            # tr2 > td
            td2 = tr2.find_element(By.TAG_NAME, "td")
            
            # td2 > table
            table3 = td2.find_element(By.TAG_NAME, "table")
            
            # table3 > tbody
            tbody3 = table3.find_element(By.TAG_NAME, "tbody")
            
            # tbody3 > tr
            tr3 = tbody3.find_element(By.TAG_NAME, "tr")
            
            # tr3 > td
            td3 = tr3.find_element(By.TAG_NAME, "td")
            
            # td3 > find all tables, get the 4th one (index 3)
            all_tables_in_td3 = td3.find_elements(By.TAG_NAME, "table")
            
            logger.info(f"📊 Found {len(all_tables_in_td3)} tables in the final TD")
            
            if len(all_tables_in_td3) < 4:
                logger.error(f"❌ Expected at least 4 tables, found only {len(all_tables_in_td3)}")
                return arbeitgeber_data, kontakt_data, kontakt_link
            
            # Get the 4th table (index 3)
            target_table = all_tables_in_td3[3]
            logger.info("✅ Found the 4th table!")
            
            # Get all TRs from this table
            target_tbody = target_table.find_element(By.TAG_NAME, "tbody")
            all_trs = target_tbody.find_elements(By.TAG_NAME, "tr")
            
            logger.info(f"📊 Found {len(all_trs)} TR elements in the target table")
            
            # Extract Arbeitgeber from 3rd TR (index 2)
            if len(all_trs) >= 3:
                arbeitgeber_tr = all_trs[2]  # 3rd TR
                logger.info("🏢 Extracting Arbeitgeber from 3rd TR...")
                
                arbeitgeber_text = self.extract_text_from_element(arbeitgeber_tr)
                arbeitgeber_data = self.parse_arbeitgeber_data(arbeitgeber_text)
                
                logger.info(f"✅ Arbeitgeber extracted: {arbeitgeber_data}")
            else:
                logger.warning(f"⚠️ Not enough TRs for Arbeitgeber (need at least 3, found {len(all_trs)})")
            
            # Extract Kontakt from 6th TR (index 5)
            if len(all_trs) >= 6:
                kontakt_tr = all_trs[5]  # 6th TR
                logger.info("👤 Extracting Kontakt from 6th TR...")
                
                kontakt_text = self.extract_text_from_element(kontakt_tr)
                kontakt_data = self.parse_kontakt_data(kontakt_text)
                
                # Try to find link in Kontakt TR
                try:
                    kontakt_links = kontakt_tr.find_elements(By.TAG_NAME, "a")
                    if kontakt_links:
                        kontakt_link = kontakt_links[0].get_attribute('href')
                        logger.info(f"🔗 Found Kontakt link: {kontakt_link}")
                except Exception as e:
                    logger.debug(f"No link found in Kontakt: {e}")
                
                logger.info(f"✅ Kontakt extracted: {kontakt_data}")
            else:
                logger.warning(f"⚠️ Not enough TRs for Kontakt (need at least 6, found {len(all_trs)})")
            
        except NoSuchElementException as e:
            logger.error(f"❌ Could not navigate DOM path: {e}")
        except Exception as e:
            logger.error(f"❌ Error extracting Arbeitgeber/Kontakt: {str(e)}")
        
        return arbeitgeber_data, kontakt_data, kontakt_link
    
    def extract_job_details(self, job_url, job_title_preview):
        """
        Extract job details from individual job posting page
        
        Args:
            job_url: URL of the job posting
            job_title_preview: Preview title from listing page
            
        Returns:
            Dictionary with extracted job data
        """
        logger.info(f"🔍 Extracting details from: {job_url}")
        
        job_data = {
            'URL': job_url,
            'Anzeigentitel': '',
            'Company_Name': '',
            'Address': '',
            'Homepage': '',
            'Contact_Person': '',
            'Telephone': '',
            'Email': '',
            'Scrape_Timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }
        
        try:
            # Load page with retry logic
            if not self.load_page_with_retry(job_url):
                logger.error(f"❌ Failed to load job page after {self.max_retries} retries: {job_url}")
                self.failed_jobs.append({'url': job_url, 'error': 'Max retries exceeded'})
                return None
            
            # Extract Anzeigentitel
            anzeigentitel_xpaths = [
                "//td[contains(text(), 'Anzeigentitel')]/following-sibling::td[1]",
                "//th[contains(text(), 'Anzeigentitel')]/following-sibling::td[1]",
                "//tr[td[contains(text(), 'Anzeigentitel')]]/td[2]",
            ]
            
            for xpath in anzeigentitel_xpaths:
                try:
                    element = self.driver.find_element(By.XPATH, xpath)
                    anzeigentitel = element.text.strip()
                    if anzeigentitel:
                        job_data['Anzeigentitel'] = anzeigentitel
                        logger.info(f"📝 Found Anzeigentitel: {anzeigentitel}")
                        break
                except NoSuchElementException:
                    continue
            
            # If still not found, use the preview title
            if not job_data['Anzeigentitel']:
                job_data['Anzeigentitel'] = job_title_preview
            
            # Extract Arbeitgeber (3rd TR) and Kontakt (6th TR) using exact DOM path
            arbeitgeber_data, kontakt_data, kontakt_link = self.extract_arbeitgeber_kontakt_data()
            
            # Populate job_data with parsed fields
            job_data['Company_Name'] = arbeitgeber_data.get('company_name', '')
            job_data['Address'] = arbeitgeber_data.get('address', '')
            job_data['Homepage'] = arbeitgeber_data.get('homepage', '')
            
            job_data['Contact_Person'] = kontakt_data.get('contact_person', '')
            job_data['Telephone'] = kontakt_data.get('telephone', '')
            job_data['Email'] = kontakt_data.get('email', '')
            
            logger.info(f"✅ Successfully extracted data from {job_url}")
            return job_data
            
        except Exception as e:
            logger.error(f"❌ Error extracting details from {job_url}: {str(e)}")
            self.failed_jobs.append({'url': job_url, 'error': str(e)})
            return None
    
    def save_to_excel(self, filename='truckerboerse_jobs_TEST.xlsx'):
        """Save scraped data to Excel file with separate columns"""
        if not self.all_jobs_data:
            logger.warning("⚠️ No data to save")
            return
        
        logger.info(f"💾 Saving {len(self.all_jobs_data)} jobs to {filename}")
        
        # Create workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Job Listings"
        
        # Define headers - URL is second to last, before Timestamp
        headers = [
            'Nr.', 
            'Anzeigentitel',
            'Company Name', 
            'Address', 
            'Homepage',
            'Contact Person',
            'Telephone',
            'Email',
            'URL', 
            'Scrape Timestamp'
        ]
        
        # Style headers
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Set column widths
        ws.column_dimensions['A'].width = 6   # Nr.
        ws.column_dimensions['B'].width = 40  # Anzeigentitel
        ws.column_dimensions['C'].width = 30  # Company Name
        ws.column_dimensions['D'].width = 40  # Address
        ws.column_dimensions['E'].width = 35  # Homepage
        ws.column_dimensions['F'].width = 25  # Contact Person
        ws.column_dimensions['G'].width = 25  # Telephone
        ws.column_dimensions['H'].width = 30  # Email
        ws.column_dimensions['I'].width = 50  # URL
        ws.column_dimensions['J'].width = 20  # Timestamp
        
        # Add data
        for idx, job in enumerate(self.all_jobs_data, 1):
            row_num = idx + 1
            
            # Write row with new order: Nr, Anzeigentitel, Company, Address, Homepage, Contact, Tel, Email, URL, Timestamp
            ws.cell(row=row_num, column=1, value=idx)
            ws.cell(row=row_num, column=2, value=job['Anzeigentitel'])
            ws.cell(row=row_num, column=3, value=job['Company_Name'])
            ws.cell(row=row_num, column=4, value=job['Address'])
            ws.cell(row=row_num, column=5, value=job['Homepage'])
            ws.cell(row=row_num, column=6, value=job['Contact_Person'])
            ws.cell(row=row_num, column=7, value=job['Telephone'])
            ws.cell(row=row_num, column=8, value=job['Email'])
            ws.cell(row=row_num, column=9, value=job['URL'])
            ws.cell(row=row_num, column=10, value=job['Scrape_Timestamp'])
            
            # Set text wrap and alignment for multi-line cells
            for col in [2, 3, 4, 5, 6, 7, 8]:
                ws.cell(row=row_num, column=col).alignment = Alignment(wrap_text=True, vertical='top')
        
        # Save workbook
        wb.save(filename)
        logger.info(f"✅ Data successfully saved to {filename}")
    
    def scrape(self):
        """Main scraping method"""
        logger.info(f"🚀 Starting TEST scrape of {self.total_pages} pages")
        start_time = datetime.now()
        
        try:
            for page_num in range(self.total_pages):
                logger.info(f"\n{'='*80}")
                logger.info(f"📄 PROCESSING PAGE {page_num + 1} of {self.total_pages} (Page Number: {page_num})")
                logger.info(f"{'='*80}")
                
                # Extract job links from current page
                job_links = self.extract_job_links_from_page(page_num)
                
                if not job_links:
                    logger.warning(f"⚠️ No jobs found on page {page_num}, continuing...")
                    continue
                
                # Process each job link
                for idx, (job_url, job_title) in enumerate(job_links, 1):
                    logger.info(f"\n🔄 Processing job {idx}/{len(job_links)} on page {page_num}")
                    logger.info(f"📋 Title: {job_title}")
                    
                    job_data = self.extract_job_details(job_url, job_title)
                    
                    if job_data:
                        self.all_jobs_data.append(job_data)
                        logger.info(f"✅ Total jobs scraped so far: {len(self.all_jobs_data)}")
                    
                    # Random delay between jobs
                    self.random_delay(1.5, 2.5)
                
                # Longer delay between pages
                if page_num < self.total_pages - 1:
                    logger.info("⏭️ Moving to next page...")
                    self.random_delay(2, 4)
        
        except KeyboardInterrupt:
            logger.info("\n\n⚠️ Scraping interrupted by user")
        except Exception as e:
            logger.error(f"❌ Unexpected error during scraping: {str(e)}")
        finally:
            # Final save and summary
            end_time = datetime.now()
            duration = end_time - start_time
            
            logger.info(f"\n{'='*80}")
            logger.info("📊 TEST SCRAPING SUMMARY")
            logger.info(f"{'='*80}")
            logger.info(f"⏱️ Duration: {duration}")
            logger.info(f"✅ Total jobs scraped: {len(self.all_jobs_data)}")
            logger.info(f"❌ Failed jobs: {len(self.failed_jobs)}")
            
            if self.all_jobs_data:
                self.save_to_excel('truckerboerse_jobs_TEST_FINAL.xlsx')
                logger.info("✅ Final TEST Excel file saved!")
            
            if self.failed_jobs:
                # Save failed jobs to a separate file
                failed_wb = Workbook()
                failed_ws = failed_wb.active
                failed_ws.title = "Failed Jobs"
                failed_ws.append(['URL', 'Error'])
                for failed in self.failed_jobs:
                    failed_ws.append([failed['url'], failed['error']])
                failed_wb.save('test_failed_jobs.xlsx')
                logger.info(f"📋 Failed jobs saved to test_failed_jobs.xlsx")
            
            self.driver.quit()
            logger.info("\n✅ Browser closed. TEST scraping complete!")


def main():
    """Main function to run the TEST scraper"""
    
    print("="*80)
    print("🧪 TRUCKERBOERSE JOB SCRAPER - TEST VERSION")
    print("="*80)
    print("\nThis is a TEST version that scrapes only the FIRST 2 PAGES")
    print("Use this to verify the script is working correctly before running the full scrape.")
    print("\nFeatures being tested:")
    print("✓ Automatic retry when 'Resource Limit Is Reached' error occurs")
    print("✓ Better Excel formatting with separate columns")
    print("✓ Improved error handling")
    print("\nEstimated test time: 5-15 minutes")
    print("Press Ctrl+C at any time to stop (progress will be saved)")
    print("\n" + "="*80 + "\n")
    
    # Configuration
    TOTAL_PAGES = 2  # TEST: Only scrape first 2 pages
    HEADLESS = False  # Set to True to run without GUI
    MAX_RETRIES = 5   # Maximum retries for resource limit errors
    
    # Create and run scraper
    scraper = TruckerBoerseScraper(
        total_pages=TOTAL_PAGES,
        headless=HEADLESS,
        max_retries=MAX_RETRIES
    )
    
    scraper.scrape()


if __name__ == "__main__":
    main()