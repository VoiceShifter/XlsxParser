import openpyxl
import re
FileObject = openpyxl.load_workbook(filename="File.xlsx")
Output = open('Output.txt', 'w', encoding="utf-8")
DaysTracker = dict()
DaysToRom = {'I' : "Odd - ", 'II' : 'Even - '}
FirstSheet = FileObject.worksheets[0]
for Index, Cell in enumerate(FirstSheet['A']):
    if (re.search("^[А-Яа-я]{5,}$", str(Cell.value)) != None):
        DaysTracker[Index] = str(Cell.value)
        #Output.write("Day of the week - " + str(Cell.value) + ": Index - " + str(Index) + '\n')
for Iterator in range (0, len(FileObject.sheetnames)):
    for gIndex, Column in enumerate(FileObject.worksheets[Iterator].iter_cols(min_col=1)): # main processing 
        GroupDetermened = False
        for Index in range(1, 76):
            if ((re.search("[А-Я]{4}-[0-9]{2}-[0-9]{2}", str(Column[Index].value)) != None) 
                and GroupDetermened == False): # check for group
                GroupDetermened = True                
                Output = open(str(Column[Index].value) + ".txt", 'w', encoding="utf-8")
                Output.write("Group is - " + str(Column[Index].value) + '\n')
                print(str(Column[Index].value))
            elif (GroupDetermened == True): # Subjects            
                if Index in DaysTracker:
                    Output.write("Day is - " + DaysTracker[Index] + '\n')
                if (FileObject.worksheets[Iterator].cell(Index, 5).value in DaysToRom):
                    Output.write(DaysToRom[FileObject.worksheets[Iterator].cell(Index, 5).value] + 
                                 str(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value).replace('\n', '') + 
                                 "  : Type - " + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 2).value) + 
                                 " : Teacher - " + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value if 
                                 str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value) != "" else "Teacher not stated") +  
                                 ": Place - " + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 4).value).replace('\n', '')+ '\n')
                # if (FileObject.worksheets[Iterator].cell(Index, 5).value == "I"):
                #     Output.write("Odd week subject - " + str(Column[Index].value).replace('\n', '') + '\n')
                # elif (FileObject.worksheets[Iterator].cell(Index, 5).value == "II"):
                #     Output.write("Even week subject - " + str(Column[Index].value).replace('\n', '') + '\n')   
                else:
                    print(FileObject.worksheets[Iterator].cell(Index, 5).value)             