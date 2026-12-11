import json
import threading
import unittest
from http.server import ThreadingHTTPServer
from urllib import error, request

from outreach_api import OutreachHandler
from students_batch import normalize_phone


def call(base, method, path, body=None, content_type="application/json", raw=None):
    data = raw if raw is not None else (
        json.dumps(body).encode() if body is not None else None
    )
    req = request.Request(base + path, data=data, method=method)
    if data is not None:
        req.add_header("Content-Type", content_type)
    try:
        with request.urlopen(req, timeout=5) as response:
            return response.status, json.loads(response.read())
    except error.HTTPError as exc:
        return exc.code, json.loads(exc.read())


class PhoneTests(unittest.TestCase):
    def test_valid_numbers(self):
        cases = {
            "9876543210": "919876543210",
            9876543210: "919876543210",
            9876543210.0: "919876543210",
            "09876543210": "919876543210",
            "+91 98765-43210": "919876543210",
            "919876543210": "919876543210",
            "+14155552671": "14155552671",
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(normalize_phone(raw), expected)

    def test_invalid_numbers(self):
        for raw in ["12345", "abc", "", None, "5876543210", "98765 4321x"]:
            with self.subTest(raw=raw):
                with self.assertRaises(ValueError):
                    normalize_phone(raw)


class ApiTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = ThreadingHTTPServer(("127.0.0.1", 0), OutreachHandler)
        cls.base = f"http://127.0.0.1:{cls.server.server_port}"
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()

    def test_health_and_root(self):
        self.assertEqual(call(self.base, "GET", "/health"), (200, {"status": "ok"}))
        status, body = call(self.base, "GET", "/")
        self.assertEqual(status, 200)
        self.assertIn("endpoints", body)

    def test_unknown_route_is_404(self):
        self.assertEqual(call(self.base, "GET", "/nope")[0], 404)

    def test_wrong_method_is_405(self):
        self.assertEqual(call(self.base, "GET", "/students/validate")[0], 405)
        self.assertEqual(call(self.base, "POST", "/health", {})[0], 405)

    def test_validate_ok(self):
        status, body = call(
            self.base, "POST", "/students/validate",
            {"name": " Asha ", "phone": 9876543210},
        )
        self.assertEqual(status, 200)
        self.assertEqual(body, {"name": "Asha", "phone": "919876543210", "valid": True})

    def test_validate_float_phone(self):
        status, body = call(
            self.base, "POST", "/students/validate",
            {"name": "Asha", "phone": 9876543210.0},
        )
        self.assertEqual(status, 200)
        self.assertEqual(body["phone"], "919876543210")

    def test_validate_rejects_bad_input(self):
        url = "/students/validate"
        self.assertEqual(call(self.base, "POST", url, {"name": "", "phone": "9876543210"})[0], 422)
        self.assertEqual(call(self.base, "POST", url, {"name": "A", "phone": "123"})[0], 422)
        self.assertEqual(call(self.base, "POST", url, {"name": "A", "phone": True})[0], 422)
        self.assertEqual(call(self.base, "POST", url, {"name": "A"})[0], 422)

    def test_validate_rejects_bad_requests(self):
        url = "/students/validate"
        self.assertEqual(call(self.base, "POST", url, raw=b"{bad")[0], 400)
        self.assertEqual(call(self.base, "POST", url, raw=b"[1]")[0], 400)
        self.assertEqual(call(self.base, "POST", url, raw=b"{}", content_type="text/plain")[0], 415)

    def test_report_shape(self):
        status, body = call(self.base, "GET", "/reports/outreach")
        self.assertEqual(status, 200)
        for key in ("sent", "pending", "records"):
            self.assertIn(key, body)


if __name__ == "__main__":
    unittest.main()
