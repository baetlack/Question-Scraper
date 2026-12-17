import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import driver_manager as dm


class DriverTests(unittest.TestCase):
    def test_archive(self):
        with tempfile.TemporaryDirectory() as folder:
            driver = dm.prepare_bundled_driver(target=Path(folder)/'driver')
            self.assertEqual(dm.sha256(driver), dm.DRIVER_SHA256)
            self.assertTrue((driver.parent/'LICENSE.chromedriver').is_file())
            self.assertTrue((driver.parent/'THIRD_PARTY_NOTICES.chromedriver').is_file())

    def test_major(self):
        self.assertEqual(dm.major_version('ChromeDriver 151.0.7922.75'), 151)
        self.assertIsNone(dm.major_version('unknown'))

    def test_selection(self):
        class WebDriverException(Exception):
            pass
        fake_webdriver = types.ModuleType('selenium.webdriver')
        fake_webdriver.Chrome = Mock()
        fake = types.ModuleType('selenium')
        fake.webdriver = fake_webdriver
        exceptions = types.ModuleType('selenium.common.exceptions')
        exceptions.WebDriverException = WebDriverException
        service = types.ModuleType('selenium.webdriver.chrome.service')
        service.Service = Mock(return_value='LOCAL_SERVICE')
        modules = {'selenium': fake, 'selenium.webdriver': fake_webdriver,
                   'selenium.common': types.ModuleType('selenium.common'),
                   'selenium.common.exceptions': exceptions,
                   'selenium.webdriver.chrome': types.ModuleType('selenium.webdriver.chrome'),
                   'selenium.webdriver.chrome.service': service}
        with tempfile.TemporaryDirectory() as folder, patch.dict(sys.modules, modules):
            driver = Path(folder)/'chromedriver.exe'; driver.touch()
            with patch.object(dm, 'local_candidates', return_value=[driver]), patch.object(dm, 'driver_version', return_value='151.0.7922.75'):
                opts = object(); log = Mock()
                dm.create_chrome(opts, '151.0.7922.80', log)
                fake_webdriver.Chrome.assert_called_once_with(service='LOCAL_SERVICE', options=opts)
                fake_webdriver.Chrome.reset_mock()
                dm.create_chrome(opts, '152.0.8000.1', log)
                fake_webdriver.Chrome.assert_called_once_with(options=opts)
                fake_webdriver.Chrome.reset_mock()
                fake_webdriver.Chrome.side_effect = [WebDriverException('session failed'), 'manager-driver']
                self.assertEqual(dm.create_chrome(opts, '151.0.7922.80', log), 'manager-driver')
                self.assertEqual(fake_webdriver.Chrome.call_count, 2)


if __name__ == '__main__':
    unittest.main()
