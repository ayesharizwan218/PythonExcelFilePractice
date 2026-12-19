
import os
from openpyxl import Workbook, load_workbook

# CREATE EXCEL FILE
if not os.path.exists("data.xlsx"):

    wb = Workbook()
    ws = wb.active

    ws.append(["ID", "Name", "Marks"])

    ws.append([1, "Ali", 85])
    ws.append([2, "Ahmed", 90])

    wb.save("data.xlsx")

    print("Excel file created successfully!")


# MAIN MENU
while True:

    print("\n===== EXCEL CRUD OPERATIONS =====")
    print("1. Create Record")
    print("2. Read Records")
    print("3. Update Record")
    print("4. Delete Record")
    print("5. Exit")

    choice = input("Enter your choice: ")


    # CREATE
    if choice == "1":

        wb = load_workbook("data.xlsx")
        ws = wb.active

        id = int(input("Enter ID: "))
        name = input("Enter Name: ")
        marks = int(input("Enter Marks: "))

        ws.append([id, name, marks])

        wb.save("data.xlsx")

        print("Record inserted successfully!")


    # READ
    elif choice == "2":

        wb = load_workbook("data.xlsx")
        ws = wb.active

        print("\nID\tName\tMarks")
        print("-------------------------")

        for row in ws.iter_rows(min_row=2, values_only=True):
            print(row[0], "\t", row[1], "\t", row[2])


    # UPDATE
    elif choice == "3":

        wb = load_workbook("data.xlsx")
        ws = wb.active

        search_id = int(input("Enter ID to update: "))

        found = False

        for row in range(2, ws.max_row + 1):

            if ws.cell(row, 1).value == search_id:

                name = input("Enter new Name: ")
                marks = int(input("Enter new Marks: "))

                ws.cell(row, 2).value = name
                ws.cell(row, 3).value = marks

                found = True
                break

        if found:
            wb.save("data.xlsx")
            print("Record updated successfully!")
        else:
            print("Record not found!")


    # DELETE
    elif choice == "4":

        wb = load_workbook("data.xlsx")
        ws = wb.active

        search_id = int(input("Enter ID to delete: "))

        found = False

        for row in range(2, ws.max_row + 1):

            if ws.cell(row, 1).value == search_id:

                ws.delete_rows(row, 1)

                found = True
                break

        if found:
            wb.save("data.xlsx")
            print("Record deleted successfully!")
        else:
            print("Record not found!")


    # EXIT
    elif choice == "5":

        print("Program terminated!")
        break

    else:

        print("Invalid choice! Try again.")
