import pandas as pd

def create_valid_excel():
    data = {
        "Experiment ID": ["EXP-2024-001", "EXP-2024-002", "EXP-2024-003"],
        "Experiment Name": ["Protein Analysis A", "Cell Culture Test", "DNA Sequencing Run"],
        "Experiment Date": ["2024-01-15", "2024-01-16", "2024-01-17"],
        "Technician Name": ["Dr. Smith", "Dr. Johnson", "Dr. Chen"],
        "Successful Run?": ["Yes", "Yes", "No"]
    }
    df = pd.DataFrame(data)
    df.to_excel("data/valid_experiments.xlsx", index=False)

def create_invalid_missing_column_excel():
    data = {
        "Experiment ID": ["EXP-2024-001"],
        "Experiment Name": ["Protein Analysis A"],
        "Experiment Date": ["2024-01-15"],
        "Successful Run?": ["Yes"]
    }
    df = pd.DataFrame(data)
    df.to_excel("data/invalid_missing_column.xlsx", index=False)

def create_invalid_multi_sheet_excel():
    df1 = pd.DataFrame({'A': [1], 'B': [2]})
    df2 = pd.DataFrame({'C': [3], 'D': [4]})
    with pd.ExcelWriter('data/invalid_multi_sheet.xlsx') as writer:
        df1.to_excel(writer, sheet_name='Sheet1', index=False)
        df2.to_excel(writer, sheet_name='Sheet2', index=False)

if __name__ == "__main__":
    create_valid_excel()
    create_invalid_missing_column_excel()
    create_invalid_multi_sheet_excel()
    print("Test Excel files created successfully.")