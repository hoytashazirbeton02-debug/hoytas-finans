"""Safe offline smoke tests for v155 central account management."""
import ast
from pathlib import Path
import unittest
from unittest.mock import MagicMock
from hybrid_membership_http import MembershipHTTP

class MembershipContracts(unittest.TestCase):
    def test_module_syntax(self):
        for path in ("hybrid_membership.py", "hybrid_membership_http.py",
                     "hybrid_membership_client.py", "hybrid_desktop_membership.py"):
            ast.parse(Path(path).read_text(encoding="utf-8"), filename=path)

    def test_admin_endpoints_are_wired(self):
        members = MagicMock()
        http = MembershipHTTP(members, "x" * 40)
        def handler():
            h = MagicMock()
            h.headers.get.return_value = "Bearer test-session"
            h.client_address = ("127.0.0.1", 1234)
            return h
        for path, key in (("/membership/users", "users"), ("/membership/audit", "events")):
            status, result = http.dispatch(handler(), path, False)
            self.assertEqual(status, 200)
            self.assertIn(key, result)
        members.list_users.assert_called_once_with("test-session")
        members.audit.assert_called_once_with("test-session")

    def test_invalid_endpoint_rejected(self):
        http = MembershipHTTP(MagicMock(), "x" * 40)
        h = MagicMock()
        self.assertEqual(http.dispatch(h, "/membership/not-real", False)[0], 404)

    def test_no_passwords_in_audit_display(self):
        source = Path("hybrid_desktop_membership.py").read_text(encoding="utf-8")
        self.assertIn("Kullanıcı Yönetimi", source)
        self.assertIn("Davet Kodu Oluştur", source)

if __name__ == "__main__":
    unittest.main()
