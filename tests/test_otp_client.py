"""Run: python -m unittest tests.test_otp_client -v   (uses a throw-away local HTTP server, no network)"""
import json
import threading
import time
import unittest
from http.server import BaseHTTPRequestHandler, HTTPServer

from app.otp_client import OtpClient, OtpServiceError

STATE = {"rows": [], "key": "k1", "calls": 0, "busy": 0, "bulk": False}


class H(BaseHTTPRequestHandler):
    def do_GET(self):
        STATE["calls"] += 1
        if self.headers.get("x-api-key") != STATE["key"]:
            self.send_response(401); self.end_headers(); self.wfile.write(b"{}"); return
        if STATE["busy"] > 0:
            STATE["busy"] -= 1
            self.send_response(429); self.send_header("Retry-After", "0"); self.end_headers(); self.wfile.write(b"{}"); return
        if "/api/otps/recent" in self.path:
            if not STATE["bulk"]:
                self.send_response(404); self.end_headers(); self.wfile.write(b"{}"); return
            body = json.dumps({"success": True, "otps": [dict(r, phone=r.get("phone", "8796701391")) for r in STATE["rows"]]}).encode()
            self.send_response(200); self.send_header("Content-Type", "application/json"); self.end_headers()
            self.wfile.write(body); return
        assert "phone=8796701391" in self.path and "since=" in self.path
        body = json.dumps({"success": True, "otps": STATE["rows"]}).encode()
        self.send_response(200); self.send_header("Content-Type", "application/json"); self.end_headers()
        self.wfile.write(body)

    def log_message(self, *a):
        pass


def row(otp, at, sender="AD-TRANSC"):
    return {"otp": otp, "received_at": at, "sender": sender}


class OtpClientTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.srv = HTTPServer(("127.0.0.1", 0), H)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.url = f"http://127.0.0.1:{cls.srv.server_port}"

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()

    def client(self, **kw):
        return OtpClient(self.url, "k1", poll_sec=0.1, **kw)

    def setUp(self):
        import app.otp_client as m
        m.MIN_GAP_SEC = 0.05; m.BUSY_COOLDOWN_SEC = 0.1
        OtpClient._bulk_ok = None; OtpClient._cache = []; OtpClient._cache_at = 0.0
        STATE["bulk"] = False

    def test_old_otp_ignored_new_one_returned_with_leading_zero(self):
        STATE["rows"] = [row("111111", "2026-12-24T10:00:00Z")]
        c = self.client(timeout_sec=5)
        before = c.snapshot("8796701391")
        threading.Timer(0.6, lambda: STATE["rows"].insert(0, row("059171", "2026-12-24T10:05:00Z"))).start()
        self.assertEqual(c.wait_for_new("8796701391", before), "059171")

    def test_bulk_endpoint_shared_by_many_windows(self):
        STATE["bulk"] = True; STATE["calls"] = 0
        STATE["rows"] = [row("111111", "2026-12-24T10:00:00Z"), dict(row("222222", "2026-12-24T10:01:00Z"), phone="9999999999")]
        c = self.client(timeout_sec=5)
        before = c.snapshot("8796701391")
        self.assertEqual(len(before), 1)  # only this number's OTP, not the other number's
        threading.Timer(0.5, lambda: STATE["rows"].insert(0, row("059171", "2026-12-24T10:05:00Z"))).start()
        got = []
        ts = [threading.Thread(target=lambda: got.append(c.wait_for_new("8796701391", before))) for _ in range(4)]
        [t.start() for t in ts]; [t.join() for t in ts]
        self.assertEqual(got, ["059171"] * 4)
        self.assertLess(STATE["calls"], 12)  # 4 windows did not make 4x the requests

    def test_timeout_when_nothing_new(self):
        STATE["rows"] = [row("111111", "2026-12-24T10:00:00Z")]
        c = self.client(timeout_sec=1)
        with self.assertRaisesRegex(OtpServiceError, "did not arrive"):
            c.wait_for_new("8796701391", c.snapshot("8796701391"))

    def test_wrong_key(self):
        with self.assertRaisesRegex(OtpServiceError, "API key"):
            OtpClient(self.url, "bad").snapshot("8796701391")

    def test_sender_filter(self):
        STATE["rows"] = []
        c = self.client(sender_regex="TRANSC", timeout_sec=1)
        before = c.snapshot("8796701391")
        STATE["rows"] = [row("222222", "2026-12-24T10:06:00Z", sender="VM-OTHER")]
        with self.assertRaises(OtpServiceError):
            c.wait_for_new("8796701391", before)

    def test_unreachable(self):
        with self.assertRaisesRegex(OtpServiceError, "not reachable"):
            OtpClient("http://127.0.0.1:1", "k1").snapshot("8796701391")

    def test_429_is_retried_not_fatal(self):
        STATE["rows"] = [row("333333", "2026-12-24T10:07:00Z")]
        STATE["busy"] = 2  # first two calls answer 429
        try:
            self.assertEqual(len(self.client().snapshot("8796701391")), 1)
        finally:
            STATE["busy"] = 0

    def test_not_configured_returns_none(self):
        self.assertIsNone(OtpClient.from_config({"otp_service_url": "https://x", "otp_api_key": ""}))


if __name__ == "__main__":
    unittest.main()
