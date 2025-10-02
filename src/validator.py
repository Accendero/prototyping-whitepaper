import pandas as pd

class ExcelValidator:
    def __init__(self, required_columns):
        self.required_columns = required_columns

    def validate(self, filepath):
        """
        Validates an Excel file based on the application's requirements.

        Args:
            filepath (str): The path to the Excel file.

        Returns:
            pd.DataFrame: A DataFrame containing the validated data.

        Raises:
            ValueError: If any validation check fails.
        """
        # FR-1.2: Check for single worksheet
        try:
            xls = pd.ExcelFile(filepath)
            if len(xls.sheet_names) > 1:
                raise ValueError("Multi-sheet workbooks are not supported.")

            df = pd.read_excel(filepath)
        except Exception as e:
            raise ValueError(f"Could not read the Excel file. It might be corrupted or not a valid .xlsx file. Details: {e}")


        # FR-1.2: Validate presence of required columns
        missing_cols = set(self.required_columns) - set(df.columns)
        if missing_cols:
            raise ValueError(f"Missing required column(s): {', '.join(missing_cols)}")

        # FR-1.2: Validate Experiment ID
        if df["Experiment ID"].isnull().any() or not df["Experiment ID"].apply(lambda x: isinstance(x, (str, int, float))).all():
            raise ValueError("Experiment ID contains empty or invalid values.")

        # FR-1.2: Validate Experiment Date
        try:
            pd.to_datetime(df["Experiment Date"], errors='raise')
        except Exception:
            raise ValueError("Experiment Date column contains invalid date formats.")

        # FR-1.2: Validate Successful Run?
        valid_bool_inputs = {'yes', 'no', 'true', 'false', '1', '0', 1, 0}
        if not df["Successful Run?"].astype(str).str.lower().isin(valid_bool_inputs).all():
            raise ValueError("'Successful Run?' column contains invalid values. Use Yes/No, True/False, or 1/0.")

        return df