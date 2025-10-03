# Lab Data Export Application Prototype

A desktop application for importing, validating, and exporting laboratory experiment data. This tool helps streamline the process of handling experiment metadata from Excel files and consolidating it with data from a central database.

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

## Specs and Templates

All data to recreate this repo can be found in the spec directory.

## License

This project has no license as it is exploratory code meant for prototyping and educational purposes.
