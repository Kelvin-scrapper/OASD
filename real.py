import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
import time
import os
import logging
from datetime import datetime
import urllib.parse

class OECDOASDScraper:
    def __init__(self, download_dir=None, headless=True):
        """URL-based OECD OASD Data Scraper using pre-configured URL"""
        self.download_dir = download_dir or os.path.join(os.getcwd(), "downloads")
        self.headless = headless
        self.setup_logging()
        self.driver = None
        
    def setup_logging(self):
        logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(message)s')
        self.logger = logging.getLogger(__name__)
        
    def setup_driver(self):
        try:
            os.makedirs(self.download_dir, exist_ok=True)
            options = uc.ChromeOptions()
            
            if self.headless:
                options.add_argument("--headless")
                options.add_argument("--disable-gpu")
                options.add_argument("--window-size=1920,1080")
            
            options.add_argument("--no-sandbox")
            options.add_argument("--disable-dev-shm-usage")
            
            prefs = {
                "download.default_directory": os.path.abspath(self.download_dir),
                "download.prompt_for_download": False
            }
            options.add_experimental_option("prefs", prefs)
            
            self.driver = uc.Chrome(options=options)
            self.wait = WebDriverWait(self.driver, 15)
            self.logger.info("Chrome driver ready")
            return True
            
        except Exception as e:
            self.logger.error(f"Chrome setup failed: {e}")
            return False
    
    def build_filtered_url(self):
        """Build URL with all required filters pre-applied"""
        # Base URL
        base = "https://data-explorer.oecd.org/vis"
        
        # Parameters according to runbook requirements
        params = {
            'lc': 'en',  # Language
            'fs[0]': 'Topic,1|Economy#ECO#|National accounts#ECO_NAD#',
            'fs[1]': 'Topic,3|Economy#ECO#|National accounts#ECO_NAD#|Financial accounts and balance sheets#ECO_NAD_FBS#|Institutional investors and households#ECO_NAD_FBS_IIH#',
            'pg': '0',
            'fc': 'Topic',
            'snb': '2',
            'df[ds]': 'dsDisseminateFinalDMZ',
            'df[id]': 'DSD_NASEC20@DF_T7II_Q',
            'df[ag]': 'OECD.SDD.NAD',
            'df[vs]': '1.0',
            'pd': ',',
            # This is the key part - pre-configure the filters
            'dq': 'A..CHE+SWE..S128+S129.....F3NONRES+F5NONRES..USD......',
            'to[TIME_PERIOD]': 'false',
            'vw': 'tb',  # Table view
            'ly[cl]': 'TIME_PERIOD',
            'ly[rs]': 'SECTOR', 
            'ly[rw]': 'INSTR_COUNTER'
        }
        
        # Build query string
        query_string = urllib.parse.urlencode(params, quote_via=urllib.parse.quote)
        full_url = f"{base}?{query_string}"
        
        self.logger.info("Built filtered URL with pre-configured filters")
        return full_url
    
    def navigate_to_filtered_data(self):
        """Navigate directly to pre-filtered data"""
        try:
            filtered_url = self.build_filtered_url()
            self.logger.info("Loading OECD Data Explorer with filters applied...")
            self.driver.get(filtered_url)
            
            # Wait for page to load
            time.sleep(10)
            
            # Check if we're on the right page
            try:
                self.wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, '[data-testid="detoolbar"]')))
                self.logger.info("Filtered page loaded successfully")
                return True
            except:
                self.logger.warning("Standard toolbar not found, checking for data table...")
                # Check if there's any data table or visualization
                if self.driver.find_elements(By.XPATH, "//table | //div[contains(@class, 'chart')] | //div[contains(@class, 'data')]"):
                    self.logger.info("Data visualization found")
                    return True
                else:
                    self.logger.error("No data found on page")
                    return False
                    
        except Exception as e:
            self.logger.error(f"Navigation error: {e}")
            return False
    
    def ensure_table_view(self):
        """Ensure we're in table view for download"""
        try:
            self.logger.info("Ensuring table view...")
            
            # Look for table view button
            table_selectors = [
                '[data-testid="table-button"]',
                '//button[contains(@aria-label, "Table")]',
                '//button[contains(text(), "Table")]',
                '//*[@title="Table"]'
            ]
            
            for selector in table_selectors:
                try:
                    if selector.startswith('//'):
                        btn = self.driver.find_element(By.XPATH, selector)
                    else:
                        btn = self.driver.find_element(By.CSS_SELECTOR, selector)
                    
                    if btn.is_displayed():
                        # Check if already pressed/active
                        if btn.get_attribute('aria-pressed') != 'true':
                            self.driver.execute_script("arguments[0].click();", btn)
                            self.logger.info("Switched to table view")
                            time.sleep(3)
                        else:
                            self.logger.info("Already in table view")
                        return True
                except:
                    continue
            
            self.logger.warning("Could not find table view button - continuing anyway")
            return True
            
        except Exception as e:
            self.logger.error(f"Table view error: {e}")
            return True  # Continue anyway
    
    def download_excel_data(self):
        """Download Excel file with enhanced button finding"""
        try:
            self.logger.info("Starting Excel download...")
            
            # Clear any modals first
            try:
                self.driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.ESCAPE)
                time.sleep(1)
            except:
                pass
            
            # Wait a bit more for the page to settle
            time.sleep(5)
            
            # Find download button using multiple strategies
            download_selectors = [
                '[data-testid="downloads-button"]',
                '[data-testid="download-button"]',
                '//button[contains(@aria-label, "Download")]',
                '//button[contains(text(), "Download")]',
                '//*[contains(@class, "download")]//button',
                '//div[@title="Download"]',
                '//*[@role="button" and contains(text(), "Download")]'
            ]
            
            download_btn = None
            for selector in download_selectors:
                try:
                    if selector.startswith('//'):
                        elements = self.driver.find_elements(By.XPATH, selector)
                    else:
                        elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                    
                    for btn in elements:
                        if btn.is_displayed() and btn.is_enabled():
                            download_btn = btn
                            self.logger.info(f"Found download button using: {selector}")
                            break
                    
                    if download_btn:
                        break
                except Exception as e:
                    continue
            
            if not download_btn:
                self.logger.error("Could not find download button")
                return False
            
            # Scroll to and click download button
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", download_btn)
            time.sleep(2)
            self.driver.execute_script("arguments[0].click();", download_btn)
            self.logger.info("Download menu opened")
            time.sleep(5)
            
            # Find Excel download option
            excel_selectors = [
                '[data-testid="excel.selection-button"]',
                '[data-testid="excel-button"]',
                '//button[contains(text(), "Excel")]',
                '//a[contains(text(), "Table in Excel")]',
                '//div[contains(text(), "Excel")]//ancestor::button',
                '//*[contains(@href, "excel") or contains(@href, ".xlsx")]'
            ]
            
            excel_btn = None
            for selector in excel_selectors:
                try:
                    if selector.startswith('//'):
                        elements = self.driver.find_elements(By.XPATH, selector)
                    else:
                        elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                    
                    for btn in elements:
                        if btn.is_displayed():
                            excel_btn = btn
                            self.logger.info(f"Found Excel option using: {selector}")
                            break
                    
                    if excel_btn:
                        break
                except:
                    continue
            
            if not excel_btn:
                # Try to find any link that might be a download link
                self.logger.warning("Standard Excel button not found, looking for download links...")
                download_links = self.driver.find_elements(By.XPATH, "//a[contains(@href, 'download') or contains(@href, 'export') or contains(@href, '.xlsx')]")
                if download_links:
                    excel_btn = download_links[0]
                    self.logger.info("Found download link")
                else:
                    self.logger.error("Could not find any Excel download option")
                    return False
            
            # Click Excel download
            self.driver.execute_script("arguments[0].click();", excel_btn)
            self.logger.info("Excel download initiated")
            
            return self.wait_for_download()
            
        except Exception as e:
            self.logger.error(f"Download error: {e}")
            return False
    
    def wait_for_download(self, timeout=60):
        """Wait for file download to complete"""
        try:
            self.logger.info("Waiting for download to complete...")
            initial_files = set(os.listdir(self.download_dir))
            start_time = time.time()
            
            while time.time() - start_time < timeout:
                current_files = set(os.listdir(self.download_dir))
                new_files = current_files - initial_files
                
                # Look for Excel files (not temp downloads)
                excel_files = []
                for f in new_files:
                    if f.endswith(('.xlsx', '.xls')) and not f.endswith('.crdownload') and not f.endswith('.tmp'):
                        excel_files.append(f)
                
                if excel_files:
                    downloaded_file = excel_files[0]
                    full_path = os.path.join(self.download_dir, downloaded_file)
                    self.logger.info(f"Download complete: {downloaded_file}")
                    return full_path
                
                time.sleep(3)
            
            self.logger.error("Download timeout")
            return False
            
        except Exception as e:
            self.logger.error(f"Download wait error: {e}")
            return False
    
    def rename_file(self, filepath, prefix="OASD_DATA_URL"):
        """Rename downloaded file"""
        try:
            date_str = datetime.now().strftime("%Y%m%d")
            extension = '.xlsx' if filepath.endswith('.xlsx') else '.xls'
            new_filename = f"{prefix}_{date_str}{extension}"
            new_path = os.path.join(os.path.dirname(filepath), new_filename)
            os.rename(filepath, new_path)
            self.logger.info(f"File renamed to: {new_filename}")
            return new_path
        except Exception as e:
            self.logger.error(f"Rename error: {e}")
            return filepath
    
    def run_first_script(self):
        """Run the first OECD data extraction"""
        try:
            self.logger.info("Starting URL-based OECD OASD data extraction...")
            
            if not self.setup_driver():
                return False
            
            if not self.navigate_to_filtered_data():
                return False
            
            if not self.ensure_table_view():
                return False
            
            result = self.download_excel_data()
            if result:
                final_path = self.rename_file(result, "OASD_DATA_URL")
                self.logger.info(f"SUCCESS! File saved: {final_path}")
                return final_path
            else:
                self.logger.error("First download failed")
                return False
                
        except Exception as e:
            self.logger.error(f"First workflow error: {e}")
            return False
    
    def run_second_script(self):
        """Run the second OECD data extraction"""
        try:
            self.logger.info("Starting second OECD data download...")
            
            if not self.setup_driver():
                return False
            
            # URL for the second script
            url = "https://data-explorer.oecd.org/vis?tm=Assets%20Overseas%20issued&pg=0&snb=2&df[ds]=dsDisseminateFinalDMZ&df[id]=DSD_FP%40DF_WI&df[ag]=OECD.DAF.CM&df[vs]=1.0&dq=NZL.A.1000%2B1121%2B1131%2B1141%2B1151%2BAS.USD._T._T._T&pd=2001%2C2023&to[TIME_PERIOD]=false&vw=tb"
            
            self.logger.info(f"Loading URL: {url}")
            self.driver.get(url)
            time.sleep(20)  # Wait for the page to load

            # Ensure we are in table view
            try:
                table_button = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, '[data-testid="table-button"]')))
                if table_button.get_attribute('aria-pressed') != 'true':
                    table_button.click()
                    self.logger.info("Switched to table view.")
                    time.sleep(5)
                else:
                    self.logger.info("Already in table view.")
            except Exception as e:
                self.logger.error(f"Could not switch to table view: {e}")
                return False

            # Download the excel file
            try:
                download_button = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, '[data-testid="downloads-button"]')))
                download_button.click()
                self.logger.info("Download button clicked.")
                time.sleep(5)

                excel_button = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, '[data-testid="excel.selection-button"]')))
                excel_button.click()
                self.logger.info("Excel download initiated.")
                
                # Wait for the download to complete
                result = self.wait_for_download()
                if result:
                    final_path = self.rename_file(result, "OASD_DATA_NZ")
                    self.logger.info(f"SUCCESS! File saved: {final_path}")
                    return final_path
                else:
                    self.logger.error("Second download failed")
                    return False

            except Exception as e:
                self.logger.error(f"Could not download excel file: {e}")
                return False

        except Exception as e:
            self.logger.error(f"Second workflow error: {e}")
            return False
    
    def run_both_scripts(self):
        """Run both scripts sequentially"""
        try:
            print("=" * 60)
            print("OECD OASD Data Extractor - Running Both Scripts")
            print("=" * 60)
            
            # Run first script
            self.logger.info("Starting first script...")
            result1 = self.run_first_script()
            
            # Clean up after first script
            self.cleanup()
            
            if result1:
                self.logger.info("First script completed successfully")
            else:
                self.logger.error("First script failed")
                return False
            
            # Add a small delay between scripts
            time.sleep(2)
            
            # Run second script
            self.logger.info("Starting second script...")
            result2 = self.run_second_script()
            
            # Clean up after second script
            self.cleanup()
            
            if result2:
                self.logger.info("Second script completed successfully")
                return True
            else:
                self.logger.error("Second script failed")
                return False
                
        except Exception as e:
            self.logger.error(f"Combined workflow error: {e}")
            return False
        finally:
            self.cleanup()
    
    def cleanup(self):
        """Clean up resources"""
        try:
            if self.driver:
                self.driver.quit()
                self.logger.info("Browser closed")
                time.sleep(1)
        except Exception as e:
            self.logger.warning(f"Cleanup warning: {e}")

def main():
    scraper = OECDOASDScraper(download_dir="./oasd_downloads", headless=True)
    success = scraper.run_both_scripts()
    
    if success:
        print(f"\n✅ SUCCESS! Both scripts completed")
        print(f"📁 Files saved in: ./oasd_downloads/")
        return True
    else:
        print(f"\n❌ FAILED - Check logs above")
        return False

if __name__ == "__main__":
    main()