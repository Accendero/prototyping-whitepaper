import unittest
import pandas as pd
import os
from src.validator import ExcelValidator

class TestExcelValidator(unittest.TestCase):

    def setUp(self):
        self.required_columns = [
            "Experiment ID", "Experiment Name", "Experiment Date",
            "Technician Name", "Successful Run?"
        ]
        self.validator = ExcelValidator(self.required_columns)

        # Create dummy test files for setup
        self.valid_file = "data/test_valid.xlsx"
        self.missing_col_file = "data/test_missing_col.xlsx"
        self.multi_sheet_file = "data/test_multi_sheet.xlsx"
        self.bad_date_file = "data/test_bad_date.xlsx"
        self.bad_bool_file = "data/test_bad_bool.xlsx"

        # Valid data
        pd.DataFrame({
            "Experiment ID": ["EXP001"], "Experiment Name": ["Test"], "Experiment Date": ["2024-01-01"],
            "Technician Name": ["Jules"], "Successful Run?": [True]
        }).to_excel(self.valid_file, index=False)

        # Missing column
        pd.DataFrame({
            "Experiment ID": ["EXP001"], "Experiment Name": ["Test"], "Experiment Date": ["2024-01-01"],
            "Technician Name": ["Jules"]
        }).to_excel(self.missing_col_file, index=False)

        # Multi-sheet
        with pd.ExcelWriter(self.multi_sheet_file) as writer:
            pd.DataFrame({"A": [1]}).to_excel(writer, sheet_name="Sheet1", index=False)
            pd.DataFrame({"B": [2]}).to_excel(writer, sheet_name="Sheet2", index=False)

        # Bad date
        pd.DataFrame({
            "Experiment ID": ["EXP001"], "Experiment Name": ["Test"], "Experiment Date": ["not-a-date"],
            "Technician Name": ["Jules"], "Successful Run?": [True]
        }).to_excel(self.bad_date_file, index=False)

        # Bad boolean
        pd.DataFrame({
            "Experiment ID": ["EXP001"], "Experiment Name": ["Test"], "Experiment Date": ["2024-01-01"],
            "Technician Name": ["Jules"], "Successful Run?": ["Maybe"]
        }).to_excel(self.bad_bool_file, index=False)


    def tearDown(self):
        # Clean up created files
        for f in [self.valid_file, self.missing_col_file, self.multi_sheet_file, self.bad_date_file, self.bad_bool_file]:
            if os.path.exists(f):
                os.remove(f)

    def test_validate_success(self):
        """Test that a valid file passes validation."""
        try:
            df = self.validator.validate(self.valid_file)
            self.assertIsInstance(df, pd.DataFrame)
            self.assertFalse(df.empty)
        except ValueError:
            self.fail("validate() raised ValueError unexpectedly!")

    def test_validate_missing_column(self):
        """Test that a file with a missing column raises ValueError."""
        with self.assertRaisesRegex(ValueError, "Missing required column"):
            self.validator.validate(self.missing_col_file)

    def test_validate_multi_sheet(self):
        """Test that a multi-sheet workbook raises ValueError."""
        with self.assertRaisesRegex(ValueError, "Multi-sheet workbooks are not supported"):
            self.validator.validate(self.multi_sheet_file)

    def test_validate_bad_date_format(self):
        """Test that a file with an invalid date format raises ValueError."""
        with self.assertRaisesRegex(ValueError, "invalid date formats"):
            self.validator.validate(self.bad_date_file)

    def test_validate_bad_boolean_value(self):
        """Test that a file with an invalid boolean value raises ValueError."""
        with self.assertRaisesRegex(ValueError, "invalid values. Use Yes/No"):
            self.validator.validate(self.bad_bool_file)

if __name__ == '__main__':
    unittest.main()