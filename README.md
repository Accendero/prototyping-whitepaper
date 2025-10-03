# Lab Data Export Application

A desktop application for importing, validating, and exporting laboratory experiment data. This tool helps streamline the process of handling experiment metadata from Excel files and consolidating it with data from a central database.

## Features

*   **Import from Excel**: Import experiment metadata from `.xlsx` files.
*   **Data Validation**: Validate imported data against a SQLite database.
*   **Data Filtering**: Filter experiments by technician, date range, or run status.
*   **Selective Export**: Choose specific experiments to export.
*   **Export to Excel**: Export the processed data to a new, clean Excel file.
*   **User-Friendly Interface**: A simple, clean GUI built with Tkinter.

## Requirements

*   Python 3.6+
*   Tkinter
*   pandas
*   openpyxl

## Installation

1.  **Clone the repository:**
    ```bash
    git clone <repository-url>
    cd <repository-directory>
    ```

2.  **Install dependencies:**
    ```bash
    pip install -r requirements.txt
    ```

## Usage

1.  **Prepare the database:**
    The application requires a mock database for testing and validation. Run the following command to create it:
    ```bash
    python create_mock_db.py
    ```
    This will create a `data/instrument_data.db` file.

2.  **Run the application:**
    ```bash
    python -m src.main
    ```

## Testing

The project includes a suite of unit tests. To run them, execute the following command from the project root:

```bash
xvfb-run python -m unittest discover tests
```

**Note:** `xvfb-run` is required to run Tkinter-based tests in a headless environment. If you are not in a headless environment, you might be able to run the tests without it.