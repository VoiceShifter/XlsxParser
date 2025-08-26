import openpyxl #День недели / O/E / 
                # Название : Тип : Препод : Кабинет
import re
FileObject = openpyxl.load_workbook(filename="File.xlsx")
Output = open('Output.txt', 'w', encoding="utf-8")
DaysTracker = dict()
DaysToRom = {'I' : "O", 'II' : 'E'}
FirstSheet = FileObject.worksheets[0]
for Index, Cell in enumerate(FirstSheet['A']):
    if (re.search("^[А-Яа-я]{5,}$", str(Cell.value)) != None):
        DaysTracker[Index + 1] = str(Cell.value)
        #Output.write("Day of the week " + str(Cell.value) + ": Index " + str(Index) + '\n')
for Iterator in range (0, len(FileObject.sheetnames)):
    for gIndex, Column in enumerate(FileObject.worksheets[Iterator].iter_cols(min_col=1)): # main processing 
        GroupDetermened = False
        Output.close()
        for Index in range(1, 76):
            if ((re.search("[А-Я]{4}-[0-9]{2}-[0-9]{2}", str(Column[Index].value)) != None) 
                and GroupDetermened == False): # check for group
                GroupDetermened = True                
                Output = open(str(Column[Index].value) + ".txt", 'w', encoding="utf-8")                
                print(str(Column[Index].value))
            elif (GroupDetermened == True): # Subjects            
                if Index in DaysTracker:
                    Output.write("D \\ " + DaysTracker[Index] + '\n')
                if (FileObject.worksheets[Iterator].cell(Index, 5).value in DaysToRom):
                    if (len(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value) <= 1):
                        Output.write(DaysToRom[FileObject.worksheets[Iterator].cell(Index, 5).value] + "\\" + "Empty\n")
                    else:
                        Output.write(DaysToRom[FileObject.worksheets[Iterator].cell(Index, 5).value] + '\\' +                                
                                    str("Электротехника" if "Электротехника" in str(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value).replace('\n', '').replace('  ', ' ') else
                                    re.sub("^ ", "" ,re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "", re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '', str(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value).replace('\n', '').replace('  ', ' ')))))
                                    + 
                                    ":T" + '\\' + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 2).value.replace('\n', '').replace('  ', ' ')) + 
                                    ":M" + '\\' + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value.replace('\n', '').replace('  ', ' ') if 
                                    str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value) != "" else "N/A") +  
                                    ":P" + '\\' + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 4).value).replace('\n', '').replace('  ', ' ') + '\n')
                else:
                    print(FileObject.worksheets[Iterator].cell(Index, 5).value)             
SheetObject = FileObject.active
CellObject = SheetObject.cell(row=1, column=1)