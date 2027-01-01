import unittest
from unittest.mock import patch
from flask import Flask
import auth
import cbcs_timetable


class FakeCBCSCursor:
    def __init__(self, conn):
        self.conn = conn
        self._rows = []

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        return False

    def execute(self, sql, params=None):
        q = " ".join(sql.strip().split())
        if "COUNT(DISTINCT timetable)" in q:
            self._rows = [{"cnt": 2}]
        elif "COUNT(DISTINCT faculty)" in q:
            self._rows = [{"cnt": 2}]
        elif "COUNT(*)" in q:
            self._rows = [{"cnt": 2}]
        elif "FROM cbcs_master_grid g1" in q:
            self._rows = [
                {
                    "tt1": "T1",
                    "day": "Mon",
                    "period": "P1",
                    "faculty": "RAPAKA RAHUL",
                    "tt2": "T2",
                    "sub2": "ASE",
                }
            ]
        else:
            self._rows = []

    def fetchone(self):
        return self._rows[0] if self._rows else None

    def fetchall(self):
        return list(self._rows)


class FakeCBCSConn:
    def cursor(self):
        return FakeCBCSCursor(self)

    def commit(self):
        pass

    def rollback(self):
        pass


class CBCSAuthAndClashTests(unittest.TestCase):
    def setUp(self):
        self.app = Flask(__name__, template_folder="../templates")
        self.app.secret_key = "test-secret"

        @self.app.route("/login")
        def login():
            return "Login Page", 200

        @self.app.route("/")
        def home():
            return "Main Home", 200

        @self.app.route("/logout")
        def logout():
            return "Logged Out", 200

        self.app.register_blueprint(cbcs_timetable.cbcs_bp)
        self.fake_db = FakeCBCSConn()

    def test_all_cbcs_routes_redirect_when_logged_out(self):
        client = self.app.test_client()
        protected_get_urls = [
            "/cbcs/",
            "/cbcs/mapping",
            "/cbcs/mapping/template",
            "/cbcs/grid",
            "/cbcs/grid/download",
            "/cbcs/faculty",
            "/cbcs/faculty/download-all",
        ]
        for url in protected_get_urls:
            resp = client.get(url)
            self.assertEqual(resp.status_code, 302, f"Expected redirect for {url}")
            self.assertIn("/login", resp.headers["Location"])

        # API returns 401 JSON with login_url when unauthenticated
        api_resp = client.post(
            "/cbcs/api/assign-slot",
            json={"timetable": "T1", "day": "Mon", "period": "P1", "subject": "DAE"},
        )
        self.assertEqual(api_resp.status_code, 401)
        self.assertIn("/login", api_resp.get_json()["login_url"])

    def test_authenticated_coordinator_can_access_cbcs_and_detect_clashes(self):
        with patch.object(cbcs_timetable, "get_db", return_value=self.fake_db):
            client = self.app.test_client()
            with client.session_transaction() as sess:
                sess["coordinator_logged_in"] = True
                sess["coordinator_user"] = "coord_admin"

            api_resp = client.post(
                "/cbcs/api/assign-slot",
                json={"timetable": "T1", "day": "Mon", "period": "P1", "subject": "DAE"},
            )
            self.assertEqual(api_resp.status_code, 200)
            payload = api_resp.get_json()
            self.assertEqual(payload["status"], "ok")
            self.assertIn("T1|Mon|P1", payload["slot_clashes"])


if __name__ == "__main__":
    unittest.main()
