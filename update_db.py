import sqlite3

conn = sqlite3.connect("mess.db")
cur = conn.cursor()

# Transactions table එකට status සහ billing_cycle columns තියෙනවද බලලා එකතු කිරීම
try:
  cur.execute(
      "ALTER TABLE transactions ADD COLUMN billing_cycle TEXT DEFAULT 'CURRENT'"
  )
except:
  pass

try:
  cur.execute(
      "ALTER TABLE transactions ADD COLUMN is_settled INTEGER DEFAULT 0"
  )
except:
  pass

conn.commit()
conn.close()
print("Database columns updated successfully!")