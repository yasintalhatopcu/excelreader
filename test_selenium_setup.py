import unittest

class TestSeleniumSetup(unittest.TestCase):
    def test_imports(self):
        # Temel import kontrolleri (tarayıcı başlatmadan)
        import selenium  # noqa: F401
        from webdriver_manager.chrome import ChromeDriverManager  # noqa: F401

if __name__ == "__main__":
    unittest.main()
