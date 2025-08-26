import sqlite3
import os

Connection = sqlite3.connect("Files.sqlite")
print(Connection)
Cursor = sqlite3.Cursor(Connection)

for file in os.listdir('.'):
    filename = os.fsdecode(file)
    if filename.endswith(".txt"): 
        print("File found")
        Cursor.execute("INSERT into Files(Name) values ('%s');" % filename[:-4])
    
Cursor.execute("Select * from Files;")
print(Cursor.fetchall())
Connection.commit()