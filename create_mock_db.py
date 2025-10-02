import sqlite3
import os

def create_mock_db(db_path="data/instrument_data.db"):
    """
    Creates a mock SQLite database with a predefined, deterministic dataset
    for testing purposes.
    """
    db_dir = os.path.dirname(db_path)
    if db_dir:
        os.makedirs(db_dir, exist_ok=True)

    if os.path.exists(db_path):
        os.remove(db_path)

    conn = sqlite3.connect(db_path)
    c = conn.cursor()

    # Create tables
    c.execute('''
        CREATE TABLE IF NOT EXISTS Instrument (
            ID INTEGER PRIMARY KEY,
            Name TEXT
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS Experiment (
            ID TEXT PRIMARY KEY,
            Name TEXT,
            Date TEXT,
            Instrument_ID INTEGER,
            FOREIGN KEY(Instrument_ID) REFERENCES Instrument(ID)
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS Sample (
            ID INTEGER PRIMARY KEY AUTOINCREMENT,
            Sample_Name TEXT,
            Experiment_ID TEXT,
            FOREIGN KEY(Experiment_ID) REFERENCES Experiment(ID)
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS Data (
            ID INTEGER PRIMARY KEY AUTOINCREMENT,
            Experiment_ID TEXT,
            Sample_ID INTEGER,
            Timestamp TEXT,
            Channel TEXT,
            Value REAL,
            FOREIGN KEY(Experiment_ID) REFERENCES Experiment(ID),
            FOREIGN KEY(Sample_ID) REFERENCES Sample(ID)
        )
    ''')

    # Insert mock data
    c.execute("INSERT OR IGNORE INTO Instrument (ID, Name) VALUES (1, 'Test-Instrument')")

    experiments = [
        ('EXP-001', 'Alpha', '2025-01-15 10:00:00', 1),
        ('EXP-002', 'Beta', '2025-01-16 11:30:00', 1),
    ]
    c.executemany("INSERT INTO Experiment (ID, Name, Date, Instrument_ID) VALUES (?, ?, ?, ?)", experiments)

    samples = [
        (1, 'Sample A1', 'EXP-001'),
        (2, 'Sample A2', 'EXP-001'),
        (3, 'Sample B1', 'EXP-002'),
    ]
    c.executemany("INSERT INTO Sample (ID, Sample_Name, Experiment_ID) VALUES (?, ?, ?)", samples)

    data_points = [
        ('EXP-001', 1, '2025-01-15 10:01:00', 'CH1', 1.23),
        ('EXP-001', 2, '2025-01-15 10:02:00', 'CH2', 1.25),
        ('EXP-002', 3, '2025-01-16 11:31:00', 'CH1', 2.50),
    ]
    c.executemany("INSERT INTO Data (Experiment_ID, Sample_ID, Timestamp, Channel, Value) VALUES (?, ?, ?, ?, ?)", data_points)

    conn.commit()
    conn.close()
    # print(f"Mock database created successfully at {db_path}")

if __name__ == "__main__":
    create_mock_db()
    print("Default mock database created at data/instrument_data.db")