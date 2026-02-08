import sqlite3

conn = sqlite3.connect("database.db")
c = conn.cursor()

c.execute("ALTER TABLE timetable ADD COLUMN branch TEXT")
c.execute("ALTER TABLE timetable ADD COLUMN year TEXT")
c.execute("ALTER TABLE timetable ADD COLUMN section TEXT")

conn.commit()
conn.close()

print("Database updated successfully")
