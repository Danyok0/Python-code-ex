import openpyxl
from openpyxl import load_workbook
import os, os.path


path = 'C:/Users/...'

num_files = len([f for f in os.listdir(path)
    if os.path.isfile(os.path.join(path, f))])
print(num_files) #количество файлов для обработки


book = [] #список с файлами
files = [] #другой список тех же файлов


for i in range(0, num_files): # создание списка с файлами (имя файла стандартное + порядковый номер)
    book += [openpyxl.open("C:..." + str(i) + ".xlsx", read_only=True)]
    i += 1
    if i == num_files:
        break
    print('step ok')


for file in book: # создание другого списка с теми же файлами (пока не знаю зачем)
    print('FILE:.....', type(file), file)
    files += [file]


def date(): # определение даты документов
    sheet = book[-1].worksheets[0]
    date1 = sheet["A2"].value
    date_2 = date1[22:]
    date_f = date_2[:15]
    return date_f

date_f = date()
print(date_f)


#current_date = int(date_f[:3])
#print(current_date)


def route(file_2): # получение каждого вида данных отдельно
    sheet = (file_2).worksheets[0]
    route1 = sheet["A1"].value
    route_f = route1[8:]
    return route_f


def application(file_2):
    sheet = file_2.worksheets[0]
    application1 = sheet["A2"].value
    application_2 = application1[9:]
    application_f = application_2[:9]
    return application_f