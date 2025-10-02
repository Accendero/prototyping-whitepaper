import pandas as pd
import os

def create_test_excel(excel_path="data/test_input.xlsx"):
    """
    Creates a mock Excel file with a predefined, deterministic dataset
    for integration testing purposes.

    The dataset is designed to align with the data created by create_mock_db.
    - EXP-001: Valid and in the DB.
    - EXP-002: Valid and in the DB.
    - EXP-003: Valid format, but not in the DB (for validation testing).
    """
    db_dir = os.path.dirname(excel_path)
    if db_dir:
        os.makedirs(db_dir, exist_ok=True)

    data = {
        "Experiment ID": ["EXP-001", "EXP-002", "EXP-003"],
        "Experiment Name": ["Alpha", "Beta", "Gamma"],
        "Experiment Date": ["2025-01-15", "2025-01-16", "2025-01-17"],
        "Technician Name": ["Dr. Test", "Dr. Test", "Dr. Test"],
        "Successful Run?": ["Yes", "Yes", "No"]
    }
    df = pd.DataFrame(data)

    if os.path.exists(excel_path):
        os.remove(excel_path)

    df.to_excel(excel_path, index=False, engine='openpyxl')

if __name__ == "__main__":
    create_test_excel()
    print("Default test Excel file created at data/test_input.xlsx")