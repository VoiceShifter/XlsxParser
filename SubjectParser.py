import openpyxl #День недели / O/E / 
                # Название : Тип : Препод : Кабинет
import re
import sqlite3
import os

FileObject = openpyxl.load_workbook(filename="File.xlsx")
DaysTracker = dict()
Subjects = set()
DaysToRom = {'I' : "O ", 'II' : 'E '}
FirstSheet = FileObject.worksheets[0]
for Index, Cell in enumerate(FirstSheet['A']):
    if (re.search("^[А-Яа-я]{5,}$", str(Cell.value)) != None):
        DaysTracker[Index + 1] = str(Cell.value)
for Iterator in range (0, len(FileObject.sheetnames)):
    for gIndex, Column in enumerate(FileObject.worksheets[Iterator].iter_cols(min_col=1)): # main processing 
        GroupDetermened = False
        for Index in range(1, 76):
            if ((re.search("[А-Я]{4}-[0-9]{2}-[0-9]{2}", str(Column[Index].value)) != None) 
                and GroupDetermened == False): # check for group
                GroupDetermened = True                
            elif (GroupDetermened == True): # Subjects            
                if Index in DaysTracker:
                    continue
                if (FileObject.worksheets[Iterator].cell(Index, 5).value in DaysToRom):
                    if (len(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value) <= 1):
                        continue                        
                    else:
                        if "Электротехника" in str(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value).replace('\n', '').replace('  ', ' ').replace("кр. ", ''):
                            Subjects.add("Электротехника")
                            print("Электротехника detected")
                        else:
                            Subjects.add(str(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value).replace('\n', '').replace('  ', ' ').replace("кр. ", ''))                                        
Buffer = []
for Index, Iterator in enumerate(Subjects):
    Iterator = re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '',  Iterator))
    if (Iterator[0] == ' '):
        Buffer.append(Iterator[1:])
    else:
        Buffer.append(Iterator)
UniqueSubjects = set(Buffer)
# for Iterator in UniqueSubjects:
#     print(Iterator)

Connection = sqlite3.connect("Diploma.sqlite")
print(Connection)
Cursor = sqlite3.Cursor(Connection)

for Iterator in UniqueSubjects:
    Cursor.execute("INSERT into Subjects(Name) values ('%s');" % Iterator)
Cursor.execute("Select * from Subjects;")
print(Cursor.fetchall())
Connection.commit()