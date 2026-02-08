import sqlite3

conn = sqlite3.connect("database.db")
cur = conn.cursor()

cur.execute("""
CREATE TABLE IF NOT EXISTS timetable (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    faculty TEXT,
    day TEXT,
    hour INTEGER,
    status TEXT,
    branch TEXT,
    year TEXT,
    section TEXT
)
""")

conn.commit()
conn.close()

print("Database created successfully")
