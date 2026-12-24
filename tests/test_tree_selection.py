import tempfile
import unittest
from pathlib import Path

from tree_selection import (
    duplicate_name_keys,
    is_selected,
    item_state,
    selected_roots,
)


class TreeSelectionTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.child = self.root / "child"
        self.nested = self.child / "nested"
        self.file = self.child / "page.pdf"

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_parent_selection_includes_descendants_and_child_can_be_excluded(self):
        rules = {
            str(self.root): (self.root, True),
            str(self.child): (self.child, False),
        }
        self.assertTrue(is_selected(self.root / "other.pdf", rules))
        self.assertFalse(is_selected(self.file, rules))
        self.assertEqual(item_state(self.root, rules), "partial")
        self.assertEqual(item_state(self.child, rules), "unchecked")
        self.assertEqual(selected_roots(rules), [self.root])

    def test_selecting_a_child_under_unselected_parent_scans_only_that_child(self):
        rules = {
            str(self.root): (self.root, False),
            str(self.file): (self.file, True),
        }
        self.assertTrue(is_selected(self.file, rules))
        self.assertFalse(is_selected(self.root / "other.pdf", rules))
        self.assertEqual(item_state(self.root, rules), "partial")
        self.assertEqual(selected_roots(rules), [self.file])

    def test_nested_reselection_overrides_an_excluded_directory(self):
        rules = {
            str(self.root): (self.root, True),
            str(self.child): (self.child, False),
            str(self.nested): (self.nested, True),
        }
        self.assertTrue(is_selected(self.nested / "page.pdf", rules))
        self.assertFalse(is_selected(self.file, rules))
        self.assertEqual(item_state(self.child, rules), "partial")

    def test_duplicate_name_keys_ignore_case_and_whitespace(self):
        records = [
            {"name": " Bao-cao.pdf "},
            {"name": "bao-cao.PDF"},
            {"name": "Bao-cao.pdf"},
            {"name": "Unique.pdf"},
        ]
        self.assertEqual(
            duplicate_name_keys(records),
            {"bao-cao.pdf"},
        )


if __name__ == "__main__":
    unittest.main()
