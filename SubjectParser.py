import openpyxl #День недели / O/E / 
                # Название : Тип : Препод : Кабинет
import re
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

for Iterator in Subjects:
    print(Iterator)