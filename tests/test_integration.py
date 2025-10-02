import unittest
import os
import pandas as pd
import sqlite3
from unittest.mock import patch

# Add project root to path to allow imports
import sys
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from src.main import App
from create_mock_db import create_mock_db
from create_test_excel import create_test_excel

class TestIntegration(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        """Ensure the data directory exists before any tests run."""
        os.makedirs("data", exist_ok=True)

    def setUp(self):
        """Set up the test environment before each test."""
        self.db_path = "data/test_integration.db"
        self.excel_path = "data/test_integration_input.xlsx"
        self.output_path = "data/test_integration_output.xlsx"

        create_mock_db(self.db_path)
        create_test_excel(self.excel_path)

        # Patch UI-blocking components
        self.patchers = {
            'asksaveasfilename': patch('src.main.filedialog.asksaveasfilename', return_value=self.output_path),
            'showinfo': patch('src.main.messagebox.showinfo'),
            'showwarning': patch('src.main.messagebox.showwarning'),
            'showerror': patch('src.main.messagebox.showerror'),
            'askokcancel': patch('src.main.messagebox.askokcancel', return_value=True)
        }
        for p in self.patchers.values():
            p.start()

        self.app = App()
        self.app.withdraw()

        self.app.db_path = self.db_path
        if self.app.db_conn:
            self.app.db_conn.close()
        self.app.connect_to_db()

    def tearDown(self):
        """Clean up the test environment after each test."""
        for p in self.patchers.values():
            p.stop()

        try:
            self.app.destroy()
        except:
            pass

        for path in [self.db_path, self.excel_path, self.output_path]:
            if os.path.exists(path):
                os.remove(path)

    def test_full_workflow(self):
        """Tests the complete workflow: import -> select -> validate -> export."""
        # 1. Verify initial state and DB connection
        self.assertTrue(self.app.db_conn)
        self.assertIn("Connected", self.app.db_status_label.cget("text"))

        # 2. Import the test Excel file
        self.app.validate_and_import_file(self.excel_path)

        # Verify import status
        self.assertEqual(self.app.import_status_list.size(), 1)
        self.assertIn("SUCCESS", self.app.import_status_list.get(0))
        self.assertEqual(len(self.app.imported_data), 3)
        self.assertEqual(len(self.app.tree.get_children()), 3)

        # 3. Simulate selecting a valid experiment (EXP-001)
        exp_id_to_select = "EXP-001"
        item_to_select = None
        # The column for Experiment ID is now at index 2 (Select, Source File, Experiment ID)
        for item_id in self.app.tree.get_children():
            if self.app.tree.item(item_id, 'values')[2] == exp_id_to_select:
                item_to_select = item_id
                break

        self.assertIsNotNone(item_to_select, f"Test experiment {exp_id_to_select} not found in Treeview")

        # Select the item by simulating a click
        self.app.selected_items[item_to_select] = True
        self.app.tree.set(item_to_select, "Select", "[x]")

        # Manually trigger the validation updates that would happen on click
        self.app.update_selection_count()
        self.app.validate_selection_against_db()

        # 4. Verify UI state after selection
        self.assertEqual(self.app.selection_count_label.cget("text"), "1 of 3 Selected")
        self.assertEqual(self.app.summary_selected.cget("text"), "1")
        self.assertEqual(self.app.summary_valid.cget("text"), "1")
        self.assertEqual(str(self.app.export_button.cget("state")), "normal")

        # 5. Export the data
        self.app.export_to_excel()

        # 6. Verify the output file
        self.assertTrue(os.path.exists(self.output_path))
        exported_df = pd.read_excel(self.output_path)

        expected_cols = ["Experiment Name", "Experiment Date", "Sample Name", "Timestamp", "Channel", "Value"]
        self.assertListEqual(list(exported_df.columns), expected_cols)

        # Check content (EXP-001 has 2 data points in the mock DB)
        self.assertEqual(len(exported_df), 2)
        self.assertEqual(exported_df["Experiment Name"].unique()[0], "Alpha")
        self.assertAlmostEqual(exported_df["Value"].sum(), 1.23 + 1.25)


if __name__ == '__main__':
    unittest.main()