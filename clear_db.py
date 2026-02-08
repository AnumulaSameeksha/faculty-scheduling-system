import sqlite3

conn = sqlite3.connect("database.db")
cur = conn.cursor()

cur.execute("DELETE FROM timetable")

conn.commit()
conn.close()

print("✅ Old timetable data cleared successfully")
