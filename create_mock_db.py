import sqlite3
import random
import os

def create_mock_db():
    # Ensure the data directory exists
    db_dir = 'data'
    os.makedirs(db_dir, exist_ok=True)
    db_path = os.path.join(db_dir, 'instrument_data.db')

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
            Sample_ID TEXT,
            Sample_Name TEXT,
            Experiment_ID TEXT,
            Well TEXT,
            FOREIGN KEY(Experiment_ID) REFERENCES Experiment(ID)
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS Data (
            ID INTEGER PRIMARY KEY AUTOINCREMENT,
            Instrument_ID INTEGER,
            Experiment_ID TEXT,
            Sample_ID INTEGER,
            Timestamp TEXT,
            Channel TEXT,
            Value REAL,
            FOREIGN KEY(Instrument_ID) REFERENCES Instrument(ID),
            FOREIGN KEY(Experiment_ID) REFERENCES Experiment(ID),
            FOREIGN KEY(Sample_ID) REFERENCES Sample(ID)
        )
    ''')

    # Insert mock data
    c.execute("INSERT OR IGNORE INTO Instrument (ID, Name) VALUES (1, 'SpectraMax i3')")
    c.execute("INSERT OR IGNORE INTO Instrument (ID, Name) VALUES (2, 'Qubit 4 Fluorometer')")

    experiments = [
        ('EXP-2024-001', 'Protein Analysis A', '2024-01-15 10:00:00', 1),
        ('EXP-2024-002', 'Cell Culture Test', '2024-01-16 11:30:00', 1),
        # EXP-2024-003 is intentionally omitted to test validation
    ]
    c.executemany("INSERT OR IGNORE INTO Experiment (ID, Name, Date, Instrument_ID) VALUES (?, ?, ?, ?)", experiments)

    samples = [
        ('S01', 'Sample A1', 'EXP-2024-001', 'A1'),
        ('S02', 'Sample A2', 'EXP-2024-001', 'A2'),
        ('S03', 'Sample B1', 'EXP-2024-002', 'B1'),
    ]
    c.executemany("INSERT OR IGNORE INTO Sample (Sample_ID, Sample_Name, Experiment_ID, Well) VALUES (?, ?, ?, ?)", samples)

    # Generate some data points
    data_points = []
    for i in range(1, 3): # For first two experiments
        for j in range(1, 4): # For each sample
            for k in range(5): # 5 data points per sample
                data_points.append((
                    1,
                    f'EXP-2024-00{i}',
                    j,
                    f'2024-01-1{4+i} {10+k}:00:00',
                    random.choice(['CH1', 'CH2']),
                    random.uniform(0.1, 5.0)
                ))
    c.executemany("INSERT INTO Data (Instrument_ID, Experiment_ID, Sample_ID, Timestamp, Channel, Value) VALUES (?, ?, ?, ?, ?, ?)", data_points)


    conn.commit()
    conn.close()
    print("Mock database created successfully at data/instrument_data.db")

if __name__ == "__main__":
    create_mock_db()