import unittest
from unittest.mock import patch

import main


class FakeResponse:
    status = 200

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, traceback):
        return False

    def read(self, limit):
        return b"<html><title>Open role</title></html>"

    def geturl(self):
        return "https://example.com/jobs/open-role"


class UrlEncodingTests(unittest.TestCase):
    def test_prepare_url_encodes_unicode_path_and_query(self):
        url = "https://example.com/jobs/泰國市場?位置=台北&lang=ไทย"

        encoded = main.prepare_url_for_request(url)

        encoded.encode("ascii")
        self.assertIn("%E6%B3%B0%E5%9C%8B%E5%B8%82%E5%A0%B4", encoded)
        self.assertIn("%E4%BD%8D%E7%BD%AE=%E5%8F%B0%E5%8C%97", encoded)

    @patch("main.urllib.request.urlopen", return_value=FakeResponse())
    def test_fetch_url_uses_ascii_safe_url(self, mocked_urlopen):
        main.fetch_url("https://example.com/jobs/泰國市場", timeout=5)

        request = mocked_urlopen.call_args.args[0]
        request.full_url.encode("ascii")
        self.assertIn("%E6%B3%B0%E5%9C%8B%E5%B8%82%E5%A0%B4", request.full_url)

    @patch("main.urllib.request.urlopen", return_value=FakeResponse())
    def test_validate_url_uses_ascii_safe_url(self, mocked_urlopen):
        valid, reason = main.validate_url("https://example.com/jobs/泰國市場", timeout=5)

        self.assertTrue(valid, reason)
        request = mocked_urlopen.call_args.args[0]
        request.full_url.encode("ascii")


if __name__ == "__main__":
    unittest.main()
