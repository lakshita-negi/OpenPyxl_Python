import openpyxl as op
import os
import msvcrt as mv

FILENAME = "Employee.xlsx"
WB_Main = None

if os.path.exists(FILENAME):
    WB_Main = op.load_workbook(FILENAME)
else:
    wb = op.Workbook()
    ws2 = wb.create_sheet("RECORD_INFO")
    ws1 = wb.active
    ws1.title = "Employee_info"

    ws2.append(["RECORD_NO"])

    heading = ["EMP_ID", "EMPLOYEE_NAME", "DEPARTMENT","DESIGNATION", "SALARY", "CITY", "EMAIL", "PHONENO"]
    ws1.append(heading)
    wb.save(FILENAME)
    WB_Main = op.load_workbook(FILENAME)


def autoID():
    ws2 = WB_Main['RECORD_INFO']
    if ws2.max_row == 1:
        last_id = 1000
    else:
        last_id = ws2.cell(row=ws2.max_row, column=1).value

    new_id = last_id + 1
    return new_id


def addDetailModule():
    os.system("cls")
    print("Add Employee Module.. ")
    print("Enter Employee Details --- \n")

    data = []
     temp = id = autoID()
    id = "EMP" + str(id)

    data.append(id)

    print(f"Employee ID -- {id}")
    data.append(input("Enter Employee Name -- "))
    data.append(input("Enter Employee Department -- "))
    data.append(input("Enter Employee Designation -- "))
    data.append(input("Enter Employee Salary -- "))
    data.append(input("Enter Employee City -- "))
    data.append(input("Enter Employee Email -- "))
    data.append(input("Enter Employee Phone Number -- "))

    ws1 = WB_Main['Employee_info']
    ws1.append(data)

    ws2 = WB_Main['RECORD_INFO']
    ws2.append([temp])

    print("\nData successfully inserted")
    WB_Main.save(FILENAME)


def showDetailModule():
    os.system("cls")
    print("Show Employee Module.. ")

    ws1 = WB_Main['Employee_info']

    h = ["EMP_ID", "EMPLOYEE_NAME", "DEPARTMENT","DESIGNATION", "SALARY", "CITY", "EMAIL", "PHONENO"]

    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<15}{h[3]:<18}{h[4]:<12}{h[5]:<15}{h[6]:<25}{h[7]:<15}")
    print("-" * 132)

    for row in ws1.iter_rows(min_row=2, values_only=True):
        print(f"{row[0]:<12}{row[1]:<20}{row[2]:<15}{row[3]:<18}{row[4]:<12}{row[5]:<15}{row[6]:<25}{row[7]:<15}")


def searchDetailModule():
    os.system("cls")
    print("Search Employee Module.. ")

    temp = input("Enter Employee ID to search -- ")

    ws1 = WB_Main['Employee_info']

    h = ["EMP_ID", "EMPLOYEE_NAME", "DEPARTMENT","DESIGNATION", "SALARY", "CITY", "EMAIL", "PHONENO"]

    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<15}{h[3]:<18}{h[4]:<12}{h[5]:<15}{h[6]:<25}{h[7]:<15}")
    print("-" * 132)

    for row in ws1.iter_rows(min_row=2, values_only=True):
        if row[0] == temp.upper():
            print(f"{row[0]:<12}{row[1]:<20}{row[2]:<15}{row[3]:<18}{row[4]:<12}{row[5]:<15}{row[6]:<25}{row[7]:<15}")
            break
    else:
        print("Record not found.")


def modifyDetailModule():
    os.system("cls")
    print("Modify Employee Module.. ")

    temp = input("Enter Employee ID to modify -- ")

    ws1 = WB_Main['Employee_info']

    h = ["EMP_ID", "EMPLOYEE_NAME", "DEPARTMENT","DESIGNATION", "SALARY", "CITY", "EMAIL", "PHONENO"]

    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<15}{h[3]:<18}{h[4]:<12}{h[5]:<15}{h[6]:<25}{h[7]:<15}")
    print("-" * 132)

    for row in range(2, ws1.max_row + 1):

        if ws1.cell(row, 1).value == temp.upper():

            print(f"{ws1.cell(row,1).value:<12}{ws1.cell(row,2).value:<20}{ws1.cell(row,3).value:<15}{ws1.cell(row,4).value:<18}{ws1.cell(row,5).value:<12}{ws1.cell(row,6).value:<15}{ws1.cell(row,7).value:<25}{ws1.cell(row,8).value:<15}")

            print(
                "\nWhat you want to modify..\n"
                "1. Employee Name\n"
                "2. Employee Department\n"
                "3. Employee Designation\n"
                "4. Employee Salary\n"
                "5. Employee City\n"
                "6. Employee Email\n"
                "7. Employee Phone Number\n"
                "8. All Records"
            )

            c = mv.getch().decode().lower()

            if c == '1':
                ws1.cell(row, 2).value = input("\nEnter Employee Name -- ")

            elif c == '2':
                ws1.cell(row, 3).value = input("Enter Employee Department -- ")

            elif c == '3':
                ws1.cell(row, 4).value = input("Enter Employee Designation -- ")

            elif c == '4':
                ws1.cell(row, 5).value = input("Enter Employee Salary -- ")

            elif c == '5':
                ws1.cell(row, 6).value = input("Enter Employee City -- ")

            elif c == '6':
                ws1.cell(row, 7).value = input("Enter Employee Email -- ")

            elif c == '7':
                ws1.cell(row, 8).value = input("Enter Employee Phone Number -- ")

            elif c == '8':
                ws1.cell(row, 2).value = input("\nEnter Employee Name -- ")
                ws1.cell(row, 3).value = input("Enter Employee Department -- ")
                ws1.cell(row, 4).value = input("Enter Employee Designation -- ")
                ws1.cell(row, 5).value = input("Enter Employee Salary -- ")
                ws1.cell(row, 6).value = input("Enter Employee City -- ")
                ws1.cell(row, 7).value = input("Enter Employee Email -- ")
                ws1.cell(row, 8).value = input("Enter Employee Phone Number -- ")
            WB_Main.save(FILENAME)

            print("\nData successfully modified")
            print(f"\n\n{ws1.cell(row,1).value:<12}{ws1.cell(row,2).value:<20}{ws1.cell(row,3).value:<15}{ws1.cell(row,4).value:<18}{ws1.cell(row,5).value:<12}{ws1.cell(row,6).value:<15}{ws1.cell(row,7).value:<25}{ws1.cell(row,8).value:<15}")
            break

    else:
        print("Record not found.")

def deleteRecordModule():
    os.system("cls")
    print("Delete Employee Module.. ")

    temp = input("Enter Employee ID to Delete -- ")
    ws1 = WB_Main['Employee_info']

    h = ["EMP_ID", "EMPLOYEE_NAME", "DEPARTMENT", "DESIGNATION", "SALARY", "CITY", "EMAIL", "PHONENO"]

    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<15}{h[3]:<18}{h[4]:<12}{h[5]:<15}{h[6]:<25}{h[7]:<15}")
    print("-" * 132)

    for row in range(2, ws1.max_row + 1):

        if ws1.cell(row, 1).value == temp.upper():

            print(f"{ws1.cell(row,1).value:<12}{ws1.cell(row,2).value:<20}{ws1.cell(row,3).value:<15}{ws1.cell(row,4).value:<18}{ws1.cell(row,5).value:<12}{ws1.cell(row,6).value:<15}{ws1.cell(row,7).value:<25}{ws1.cell(row,8).value:<15}")

            print("You want to delete.. Press 1 else any key")

            c = mv.getch().decode().lower()

            if c == '1':
                ws1.delete_rows(row)
                WB_Main.save(FILENAME)
                print("\nData successfully deleted")
                break

    else:
        print("\nRecord not found.")


def MainModule():
    os.system("cls")

    print("Employee Data Entry Form")
    print("1. Add Data")
    print("2. Show Data")
    print("3. Search Data")
    print("4. Modify Data")
    print("5. Delete Data")
    print("\nChoose any of them.. ")

    c = mv.getch().decode().lower()

    if c == '1':
        addDetailModule()

    elif c == '2':
        showDetailModule()

    elif c == '3':
        searchDetailModule()

    elif c == '4':
        modifyDetailModule()

    elif c == '5':
        deleteRecordModule()

    print("\nDo you want to continue.. Press 1 else any key... ")
    c = mv.getch().decode().lower()

    if c == '1':
        MainModule()
    
MainModule()

