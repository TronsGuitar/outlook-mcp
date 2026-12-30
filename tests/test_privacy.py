import unittest
from unittest.mock import patch
from outlook_mcp import server as s


def item(cls):
    return {"id": "abc=", "singleValueExtendedProperties": [
        {"id": "String 0x1a", "value": cls}]}


class Privacy(unittest.TestCase):
    def test_deny_unknown(self):
        for m in [{}, item("IPM.StickyNote"), item("IPM.Contact"), item("IPM.NoteFake")]:
            self.assertFalse(s._matches(m, False))
        self.assertTrue(s._matches(item("IPM.Note"), False))

    def test_direct_read_stops_before_body(self):
        for enabled in [False, True]:
            with patch.object(s, "NOTES_ENABLED", enabled), patch.object(
                    s, "_graph_get", return_value=item("IPM.StickyNote")) as get:
                self.assertRaises(ValueError, s.get_message, "abc=")
                self.assertEqual(get.call_count, 1)
                self.assertEqual(get.call_args.args[1]["$select"], "id")

    def test_changed_class(self):
        with patch.object(s, "_graph_get", side_effect=[item("IPM.Note"), item("IPM.StickyNote")]):
            self.assertRaises(ValueError, s.get_message, "abc=")

    def test_search_inbox_and_path(self):
        with patch.object(s, "_graph_get", side_effect=[
                {"value": [{"id": "abc="}]}, item("IPM.StickyNote"),
                {"value": [item("IPM.StickyNote"), {}, item("IPM.Note")]}]):
            self.assertEqual(s.search_mail("test"), [])
            self.assertEqual(len(s.list_recent_mail()), 1)
            self.assertRaises(ValueError, s.get_message, "../messages?$select=body")

    def test_notes(self):
        self.assertFalse(s._matches(item("IPM.StickyNote"), True))
        with patch.object(s, "NOTES_ENABLED", True):
            self.assertTrue(s._matches(item("IPM.StickyNote"), True))
            self.assertFalse(s._matches(item("IPM.Note"), True))
            self.assertNotIn("body", s._note_summary({"id": "abc", "body": "private"}))
