import unittest

import httpx

from error_text import describe_error, describe_error_record


def _status_error(status: int) -> httpx.HTTPStatusError:
    request = httpx.Request("GET", "https://example.invalid/x")
    response = httpx.Response(status, request=request)
    return httpx.HTTPStatusError("boom", request=request, response=response)


class DescribeErrorTest(unittest.TestCase):
    def test_status_from_exception(self) -> None:
        self.assertIn("404", describe_error(_status_error(404)))
        self.assertIn("429", describe_error(_status_error(429)))
        self.assertIn("伺服器錯誤", describe_error(_status_error(503)))

    def test_status_from_record_string(self) -> None:
        text = (
            "HTTPStatusError: Server error '502 Bad Gateway' for url 'https://x'\n"
            "For more information check: https://y"
        )
        self.assertEqual(describe_error(text), "ECHA 伺服器錯誤（502），請稍後再試")

    def test_network_errors(self) -> None:
        self.assertIn("逾時", describe_error(httpx.ReadTimeout("timed out")))
        self.assertIn("逾時", describe_error("ConnectTimeout: "))
        self.assertIn("無法連線", describe_error(httpx.ConnectError("refused")))
        self.assertIn("中斷", describe_error("RemoteProtocolError: closed"))

    def test_unknown_keeps_first_line(self) -> None:
        self.assertEqual(describe_error(ValueError("bad\nmore")), "bad")
        self.assertEqual(describe_error("plain text"), "plain text")
        self.assertTrue(describe_error("x" * 500).endswith("…"))

    def test_record(self) -> None:
        record = {
            "stage": "classifications",
            "error": "ReadTimeout: ",
            "identifier": "71-43-2",
            "category_source": "industry",
        }
        self.assertEqual(
            describe_error_record(record),
            "71-43-2・業界分類報告：連線逾時，請檢查網路或稍後再試",
        )
        detail = {"stage": "hazard_statements", "error": "ValueError: x",
                  "rml_id": "100.000.685", "category_source": "harmonized"}
        self.assertEqual(describe_error_record(detail), "100.000.685・調和報告的危害聲明：x")


if __name__ == "__main__":
    unittest.main()
