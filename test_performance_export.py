"""Focused offline tests for report shape, attribution, and Excel export."""

import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

import performance_export as p


class FakeClient:
    def __init__(self):
        self.calls = []

    def get(self, path, **params):
        self.calls.append((path, params))
        if path == "/tickets":
            if params:
                return {"tickets": [], "hasMore": False}
            return {"tickets": [
                {"id": "chat-a", "updatedAt": "2026-07-02T15:00:00Z"},
                {"id": "chat-b", "updatedAt": "2026-07-01T13:00:00Z"},
            ], "hasMore": True}
        if path.endswith("/messages"):
            if "chat-b" in path:
                return {"messages": [], "hasMoreBefore": False}
            if not params:
                return {"messages": [
                    {"id": "m1", "createdAt": "2026-07-02T10:00:00Z", "fromMe": False},
                    {"id": "m2", "createdAt": "2026-07-02T10:02:00Z", "fromMe": True, "userId": "brenda", "isNote": False},
                    {"id": "m3", "createdAt": "2026-07-02T10:03:00Z", "fromMe": True, "userId": "yesika", "isNote": True},
                    {"id": "m4", "createdAt": "2026-07-02T10:04:00Z", "fromMe": True, "userId": None},
                ], "hasMoreBefore": True}
            return {"messages": [{"id": "old", "createdAt": "2026-06-30T10:00:00Z", "fromMe": False}], "hasMoreBefore": False}
        raise AssertionError(path)


class ExportTests(unittest.TestCase):
    def test_resolve_users_requires_unique_exact_first_name(self):
        users = [{"id": "1", "name": "Roc�o Perez"}, {"id": "2", "name": "Brenda Soto"}, {"id": "3", "name": "Yesika M."}]
        self.assertEqual(p.resolve_users(users, {}), {"Brenda": "2", "Rocio": "1", "Yesika": "3"})
        with self.assertRaises(ValueError):
            p.resolve_users(users + [{"id": "4", "name": "Brenda X"}], {})

    def test_report_uses_user_specific_and_csat_fields(self):
        report = {"timezone": "America/Lima", "created": {"total": 3, "noResponse": 1, "inProgress": 2, "avgFirstResponseSeconds": 500},
                  "resolved": {"total": 2}, "users": [{"id": "brenda", "conversations": 4, "avgFirstResponseSeconds": 40, "avgHandlingSeconds": 60}],
                  "csat": {"byUser": [{"id": "brenda", "sent": 2, "responded": 1, "avgRating": 5}]}}
        row = p.report_row(report, "Brenda", "brenda")
        self.assertEqual(row, ["Brenda", "brenda", 4, 3, 2, 1, 2, 40, 60, 500, 2, 1, 5])

    def test_actions_attribute_by_message_sender_not_ticket_owner(self):
        fake = FakeClient()
        rows, visited = p.fetch_actions(fake, {"Brenda": "brenda", "Rocio": "rocio", "Yesika": "yesika"}, date(2026, 7, 1), date(2026, 7, 31))
        self.assertEqual(visited, 2)
        self.assertEqual([r[6] for r in rows], ["Respuesta", "Nota interna"])
        self.assertEqual(rows[0][8], 2)
        self.assertIsNone(rows[1][8])
        days, chats = p.action_summaries(rows)
        self.assertEqual(len(days), 2)
        self.assertEqual(len(chats), 2)

    def test_empty_template_has_all_sheets_and_no_fabricated_metrics(self):
        with tempfile.TemporaryDirectory() as temp:
            output = Path(temp) / "template.xlsx"
            p.write_book(output, {}, date(2026, 7, 1), date(2026, 12, 13), {}, 0, False)
            book = load_workbook(output, read_only=True)
            self.assertEqual(book.sheetnames, list(p.HEADERS))
            self.assertEqual(book["Agentes_dia"].max_row, 1)
            self.assertEqual(book["Mensajes"].max_row, 1)
            book.close()


if __name__ == "__main__":
    unittest.main()

