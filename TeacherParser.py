import openpyxl #День недели / O/E / 
                # Название : Тип : Препод : Кабинет
import re
from collections import namedtuple
from collections import defaultdict
from datetime import datetime
import os.path

def SortFuntion(Parameter):
    return Parameter[1]

FileObject = openpyxl.load_workbook(filename="File.xlsx")
DaysTracker = dict()
Teachers = []
GroupName = ""
CurrentDay = ""

DaysToRom = {'I' : "O", 'II' : 'E'}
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
                GroupName = str(Column[Index].value)
                
                #Output = open(str(Column[Index].value) + ".txt", 'w', encoding="utf-8")                
                print(str(Column[Index].value))
            elif (GroupDetermened == True): # Subjects            
                if Index in DaysTracker:
                    CurrentDay = str(DaysTracker[Index])
                if (FileObject.worksheets[Iterator].cell(Index, 5).value in DaysToRom):
                    if (len(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value) <= 1):
                        continue
                    elif(str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value).replace('\n', '') != ""):
                        Teachers.append([str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value).replace('\n', ''),
                                          str(FileObject.worksheets[Iterator].cell(Index, 3).value).replace('\n', '') if 
                                          (str(FileObject.worksheets[Iterator].cell(Index, 3).value).replace('\n', '') != 'None') 
                                          else str(FileObject.worksheets[Iterator].cell(Index - 1, 3).value).replace('\n', ''),
                                        DaysToRom[FileObject.worksheets[Iterator].cell(Index, 5).value].replace('\n', ''), 
                           re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '', str(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value).replace('\n', ''))),
                           str(FileObject.worksheets[Iterator].cell(Index, gIndex + 2).value).replace('\n', ''),
                           str(FileObject.worksheets[Iterator].cell(Index, gIndex + 4).value).replace('\n', ''),
                           str(CurrentDay).replace('\n', ''), 
                           str(GroupName)]
                           ) 
                        # Output.write(DaysToRom[FileObject.worksheets[Iterator].cell(Index, 5).value] + 
                        #             str(FileObject.worksheets[Iterator].cell(Index, gIndex + 1).value).replace('\n', '') + 
                        #             ":T " + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 2).value) + 
                        #             " : M " + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value if 
                        #             str(FileObject.worksheets[Iterator].cell(Index, gIndex + 3).value) != "" else "N/A") +  
                        #             ":P " + str(FileObject.worksheets[Iterator].cell(Index, gIndex + 4).value).replace('\n', '')+ '\n')          

day_order = {
    "ПОНЕДЕЛЬНИК": 1,
    "ВТОРНИК": 2,
    "СРЕДА": 3,
    "ЧЕТВЕРГ": 4,
    "ПЯТНИЦА": 5,
    "СУББОТА": 6,
    "ВОСКРЕСЕНЬЕ": 7
}
def sort_schedule(subjects):
    def time_key(time_str):
        return datetime.strptime(time_str, '%H-%M')

    return sorted(subjects, key=lambda x: (x[0], day_order.get(x[6].strip(), 0), time_key(x[1]), x[2]))

SortedTeachers = sort_schedule(Teachers)



MinimizedList = []
IsSame = True
LastEntry = SortedTeachers[0]
MinimizedItem = LastEntry
MinimizedItem[-1] = [MinimizedItem[-1]]
for Index in range(1, len(SortedTeachers)):
    IsSame = True
    for Inner in range(0, len(SortedTeachers[Index]) - 1):        
        if LastEntry[Inner] != SortedTeachers[Index][Inner]:
            MinimizedList.append(MinimizedItem)
            IsSame = False
            LastEntry = SortedTeachers[Index]
            MinimizedItem = LastEntry
            MinimizedItem[-1] = [MinimizedItem[-1]]
            break
    if IsSame == True:        
        MinimizedItem[7].append(SortedTeachers[Index][7]) 
        LastEntry = SortedTeachers[Index]       






IsNew = True
TeachersName = ''
Day = ''
Teachers = open("Teachers.txt", 'w', encoding="utf-8")
for Iterator in MinimizedList:    
    if TeachersName != Iterator[0]:
        Day=Iterator[6]
        TeachersName = Iterator[0]
        Teachers.write(Iterator[0] + '\n')
        Output = open(Iterator[0] + ".txt", 'w', encoding="utf-8")
        if len(Iterator[7]) == 1:
            Output.write("D \\ " + Day + "\n" + Iterator[2] + "\\" + re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '',  Iterator[3])) + ":T\\"  + 
                    Iterator[1] + ":C\\" + Iterator[4] + ":P\\" + 
                    Iterator[5] + ":G\\" + Iterator[7][0] + '\n')
        else:
            Output.write("D \\ " + Day + "\n" + Iterator[2] + "\\" + re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '',  Iterator[3])) + ":T\\"  + 
                    Iterator[1] + ":C\\" + Iterator[4] + ":P\\" + 
                    Iterator[5] + ":G\\")
            for InnerIterator in Iterator[7]:
                Output.write(InnerIterator + " ")
            Output.write("\n") 
        Output.close()    
    elif(Day==Iterator[6]):
        Output = open(Iterator[0] + ".txt", 'a', encoding="utf-8")
        if len(Iterator[7]) == 1:
            Output.write(Iterator[2] + "\\" + re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '',  Iterator[3])) + ":T\\"  + 
                    Iterator[1] + ":C\\" + Iterator[4] + ":P\\" + 
                    Iterator[5] + ":G\\" + Iterator[7][0] + '\n')
        else:
            Output.write(Iterator[2] + "\\" + re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '',  Iterator[3])) + ":T\\"  + 
                    Iterator[1] + ":C\\" + Iterator[4] + ":P\\" + 
                    Iterator[5] + ":G\\")
            for InnerIterator in Iterator[7]:
                Output.write(InnerIterator + " ")
            Output.write("\n")
        Output.close()
    else: 
        Day=Iterator[6]
        Output = open(Iterator[0] + ".txt", 'a', encoding="utf-8")
        if len(Iterator[7]) == 1:
            Output.write("D \\ " + Day + "\n" + Iterator[2] + "\\" + re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '',  Iterator[3])) + ":T\\"  + 
                    Iterator[1] + ":C\\" + Iterator[4] + ":P\\" + 
                    Iterator[5] + ":G\\" + Iterator[7][0] + '\n')
        else:
            Output.write("D \\ " + Day + "\n" + Iterator[2] + "\\" + re.sub("^(кр\.){0,} ([0-9]{1,2}[,. -]{1,4}){1,4}н\. ", "",re.sub("^([0-9]{1,2}[,. -]{1,4}){1,4}н\.", '',  Iterator[3])) + ":T\\"  + 
                    Iterator[1] + ":C\\" + Iterator[4] + ":P\\" + 
                    Iterator[5] + ":G\\")
            for InnerIterator in Iterator[7]:
                Output.write(InnerIterator + " ")
            Output.write("\n")
        Output.close()
