from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font

wb = load_workbook("students.xlsx")
ws = wb.active
if ws["A1"].value is None:
    ws["A1"] = "ID"
    ws["B1"] = "name"
    ws["C1"] = "age"
    ws["D1"] = "major"
    ws["E1"] = "GPA"
for i in range(ws.max_row, 1, -1):
    if ws["A" + str(i)].value is None:
        ws.delete_rows(i)
while(True):
    print("Choose on of the actions:")
    print("1 to add a new student data")
    print("2 to delete a student's data")
    print("3 to change the data about student")
    print("4 show all students data")
    print("0 to end this session")
    a = int(input("Enter:"))
    if a == 1:
        id = input("ID:")
        name = input("name:")
        age = int(input("age:"))
        major = input("major:")
        gpa = float(input("gpa:"))
        t = 1
        for i in range(2, ws.max_row + 1):
            if ws["A" + str(i)].value == id:
                t = 0
                break
        student = {
            "id": id,
            "name": name,
            "age": age,
            "major": major,
            "gpa": gpa
        }
        if t == 1:
            ws.append(list(student.values()))
            if ws['E' + str(ws.max_row)].value >= 3.34:
                ws['E' + str(ws.max_row)].font = Font(color="008000", bold = True)
            elif ws['E' + str(ws.max_row)].value >= 2.67:
                ws['E' + str(ws.max_row)].font = Font(color="B5C509", bold = True)
            elif ws['E' + str(ws.max_row)].value >= 2:
                ws['E' + str(ws.max_row)].font = Font(color="800000", bold = True)

    elif a == 2:
        target = input("Write the ID of the student:")
        for i in range(2, ws.max_row + 1):
            if ws["A" + str(i)].value == target:
                ws.delete_rows(i)
                break
    elif a == 3:
        row = None
        target = input("Write the ID of the student:")
        for i in range(2, ws.max_row + 1):
            if ws["A" + str(i)].value == target:
                row = i
                break
        if row is None: 
            print("Student not found")
            continue
        print("Choose one of the options you want to change:")
        print("1 Name")
        print("2 age")
        print("3 major")
        print("4 gpa")
        b = int(input())
        if b == 1:
            new = input("Write the new name:")
            ws["B" + str(row)].value = new
        elif b == 2:
            new = int(input("Write the new age:"))
            ws["C" + str(row)].value = new
        elif b == 3:
            new = input("Write the new major:")
            ws["D" + str(row)].value = new
        elif b == 4:
            new = float(input("Write the new gpa:"))
            ws["E" + str(row)].value = new
    elif a == 4:
        print(f"{'ID':<5} | {'Name':<10} | {'Age':<5} | {'Major':<15} | {'GPA':<5}")
        for i in range(2, ws.max_row + 1):
            print(f"{ws['A'+str(i)].value:<5} | {ws['B'+str(i)].value:<10} | {ws['C'+str(i)].value:<5} | {ws['D'+str(i)].value:<15} | {ws['E'+str(i)].value:<5}")
    elif a == 0:
        print("End of the session")
        break
    wb.save("students.xlsx")