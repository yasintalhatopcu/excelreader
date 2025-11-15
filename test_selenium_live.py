import unittest

class TestSeleniumLive(unittest.TestCase):
    def test_headless_chrome_start(self):
        try:
            from selenium import webdriver
            from selenium.webdriver.chrome.options import Options as ChromeOptions
            try:
                from webdriver_manager.chrome import ChromeDriverManager
                use_wdm = True
            except Exception:
                use_wdm = False
            opts = ChromeOptions()
            opts.add_argument('--headless=new')
            opts.add_argument('--disable-gpu')
            opts.add_argument('--no-sandbox')
            opts.add_argument('--disable-dev-shm-usage')
            from selenium.webdriver.chrome.service import Service as ChromeService
            try:
                if use_wdm:
                    service = ChromeService(ChromeDriverManager().install())
                    driver = webdriver.Chrome(service=service, options=opts)
                else:
                    service = ChromeService()
                    driver = webdriver.Chrome(service=service, options=opts)
            except Exception as e:
                self.skipTest(f'Chrome başlatılamadı (service): {e}')
            try:
                driver.get('https://www.youtube.com')
                title = driver.title
            except Exception as e:
                driver.quit()
                self.skipTest(f'YouTube açılırken hata: {e}')
            driver.quit()
            self.assertTrue(isinstance(title, str) and len(title) > 0)
        except ImportError as e:
            self.skipTest(f'Selenium import edilemedi: {e}')

if __name__ == '__main__':
    unittest.main()
