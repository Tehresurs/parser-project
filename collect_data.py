import os
import re
import win32com.client as win32
from docx import Document
from openpyxl import Workbook
from datetime import datetime

# Папка с документами
folder = r"all_reports"

# Проверка существования папки
if not os.path.exists(folder):
    print(f"Ошибка: Папка '{folder}' не найдена!")
    print(f"Пожалуйста, создайте папку '{folder}' рядом со скриптом и поместите туда файлы.")
    input("Нажмите Enter для выхода...")
    exit()

# Списки для хранения данных
col1_data = []       # A: Предпоследняя строка, 1-я ячейка
col2_3_4_data = []   # B-D: 2-я строка, 4-6 ячейки
col5_data = []       # E: 3-я строка, 2-я ячейка (дата)
file_names = []      # F: Имя файла до "_"

# --- Словарь для замены значений в F и Г ---
replace_dict = {
    "Евракор": 'АО «Евракор»',
    "Лесные технологии": 'ООО «Лесные Технологии»',
    "НГП": 'ООО НИПИ «Нефтегазпроект»',
    "НГСК": 'ООО «Новая Газовая Строительная Компания»',
    "РНГМ-ГРУПП": 'АО «РНГМ-ГРУПП»',
    "Сибитек": 'АО «Сибитек»',
    "ТВС": 'ООО «ТюменьВторСырье»',
    "ТГК": 'ООО «ТюменьГеоКом»',
    "ТПС": 'ООО ЭПЦ «Трубопроводсервис»',
    "ТЭКПРО": 'ООО «ТЭКПРО»',
    "УГГ": 'ООО «УралГеоГрупп»',
    "ЭСМ": 'ООО «ЭнергоСтройМонтаж»',
    "ЮГС": 'ООО «Юграгидрострой»',
    "ЮНС": 'ООО «Югранефтестрой»',
    "ЮПИ": 'ООО «Югорский проектный институт»',
    "РОСЭКСПО": 'ООО «РОСЭКСПО»'
}

# --- Функция для поиска даты ---
def extract_date(text):
    match = re.search(r'(\d{2})\.(\d{2})\.(\d{2,4})', text)
    if match:
        day, month, year = match.groups()
        year = int(year)
        if year < 100:
            year += 2000
        try:
            return datetime(year, int(month), int(day))
        except:
            return None
    return None

# --- Обработка docx ---
def process_docx(file_path, short_name):
    doc = Document(file_path)
    for table in doc.tables:
        # A
        if len(table.rows) >= 2:
            val = table.cell(len(table.rows)-2,0).text.strip()
            col1_data.append(val if val else "")
        else:
            col1_data.append("")

        # B-D
        if len(table.rows) >=2 and len(table.rows[1].cells) >=6:
            row = table.rows[1]
            vals = []
            for idx in [3,4,5]:
                try: vals.append(row.cells[idx].text.strip())
                except: vals.append("")
            if all(v==vals[0] for v in vals):
                col2_3_4_data.append([vals[0],"",""])
            else:
                col2_3_4_data.append(vals)
        else:
            col2_3_4_data.append(["","",""])

        # E
        if len(table.rows)>=3 and len(table.rows[2].cells)>=2:
            text = table.rows[2].cells[1].text.strip()
            date_val = extract_date(text)
            col5_data.append(date_val)
        else:
            col5_data.append(None)

        # F
        file_names.append(short_name)

# --- Обработка doc через COM ---
def process_doc(file_path, short_name):
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    doc = word.Documents.Open(file_path)
    try:
        for table in doc.Tables:
            # A
            if table.Rows.Count >= 2:
                val = table.Cell(table.Rows.Count-1,1).Range.Text.replace("\r","").replace("\x07","").strip()
                col1_data.append(val if val else "")
            else:
                col1_data.append("")

            # B-D
            if table.Rows.Count >=2 and table.Columns.Count >=6:
                vals = []
                for idx in [4,5,6]:
                    try:
                        text = table.Cell(2, idx).Range.Text.replace("\r","").replace("\x07","").strip()
                    except:
                        text = ""
                    vals.append(text)
                if all(v==vals[0] for v in vals):
                    col2_3_4_data.append([vals[0],"",""])
                else:
                    col2_3_4_data.append(vals)
            else:
                col2_3_4_data.append(["","",""])

            # E
            if table.Rows.Count >=3 and table.Columns.Count>=2:
                try:
                    text = table.Cell(3,2).Range.Text.replace("\r","").replace("\x07","").strip()
                    date_val = extract_date(text)
                    col5_data.append(date_val)
                except:
                    col5_data.append(None)
            else:
                col5_data.append(None)

            # F
            file_names.append(short_name)
    finally:
        doc.Close(False)
        word.Quit()

# --- Обход файлов ---
files_processed = 0
for file in os.listdir(folder):
    path = os.path.join(folder,file)
    if os.path.isdir(path):
        continue
    short_name = os.path.splitext(file)[0].split("_")[0]
    if file.lower().endswith(".docx"):
        process_docx(path, short_name)
        files_processed += 1
    elif file.lower().endswith(".doc"):
        process_doc(path, short_name)
        files_processed += 1

if files_processed == 0:
    print(f"В папке '{folder}' не найдено файлов .doc или .docx")
    input("Нажмите Enter для выхода...")
    exit()

# --- Запись в Excel ---
wb = Workbook()
ws = wb.active
ws.title = "Data"

# Добавляем шапку
headers = ["A", "B", "C", "D", "E", "F", "Подрядная организация"]
for col, header in enumerate(headers, start=1):
    ws.cell(row=1, column=col, value=header)

max_len = max(len(col1_data), len(col2_3_4_data), len(col5_data), len(file_names))
for i in range(max_len):
    row_idx = i + 2  # с 2-й строки после шапки
    val1 = col1_data[i] if i < len(col1_data) else ""
    vals2_3_4 = col2_3_4_data[i] if i < len(col2_3_4_data) else ["","",""]
    val5 = col5_data[i] if i < len(col5_data) else None
    fname = file_names[i] if i < len(file_names) else ""

    ws.cell(row=row_idx, column=1, value=val1)         # A
    ws.cell(row=row_idx, column=2, value=vals2_3_4[0]) # B
    ws.cell(row=row_idx, column=3, value=vals2_3_4[1]) # C
    ws.cell(row=row_idx, column=4, value=vals2_3_4[2]) # D

    # E
    e_cell = ws.cell(row=row_idx, column=5, value=val5)
    if val5:
        e_cell.number_format = "DD.MM.YYYY"

    # F: короткое имя файла
    ws.cell(row=row_idx, column=6, value=fname)

    # Г: Полное наименование подрядной организации из словаря
    contractor_name = replace_dict.get(fname, fname)
    ws.cell(row=row_idx, column=7, value=contractor_name)
    
wb.save("dataFiles.xlsx")
print("Готово! Данные сохранены в dataFiles.xlsx")
input("Нажмите Enter для выхода...")
