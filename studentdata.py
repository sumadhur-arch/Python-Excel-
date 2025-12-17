from openpyxl import Workbook, load_workbook
import os

FILE = "student_data.xlsx"

# Create Excel file if not exists
if not os.path.exists(FILE):
    wb = Workbook()
    ws = wb.active
    ws.append(["Roll No", "Name", "Maths", "Science", "English", "Total", "Average"])
    wb.save(FILE)

# ---------------- ADD STUDENT ----------------
def add_student():
    wb = load_workbook(FILE)
    ws = wb.active

    roll = input("Roll No: ")
    name = input("Name: ")
    m = int(input("Maths: "))
    s = int(input("Science: "))
    e = int(input("English: "))

    total = m + s + e
    avg = total / 3

    ws.append([roll, name, m, s, e, total, avg])
    wb.save(FILE)

    print("✅ Student Added\n")

# ---------------- SEARCH STUDENT ----------------
def search_student():
    roll = input("Enter Roll No to Search: ")
    wb = load_workbook(FILE)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == roll:
            print("🎯 Student Found:", row)
            return

    print("❌ Student Not Found\n")

# ---------------- UPDATE STUDENT ----------------
def update_student():
    roll = input("Enter Roll No to Update: ")
    wb = load_workbook(FILE)
    ws = wb.active

    for row in ws.iter_rows(min_row=2):
        if row[0].value == roll:
            row[2].value = int(input("New Maths: "))
            row[3].value = int(input("New Science: "))
            row[4].value = int(input("New English: "))

            total = row[2].value + row[3].value + row[4].value
            row[5].value = total
            row[6].value = total / 3

            wb.save(FILE)
            print("✏️ Student Updated\n")
            return

    print("❌ Student Not Found\n")

# ---------------- DELETE STUDENT ----------------
def delete_student():
    roll = input("Enter Roll No to Delete: ")
    wb = load_workbook(FILE)
    ws = wb.active

    for i in range(2, ws.max_row + 1):
        if ws.cell(row=i, column=1).value == roll:
            ws.delete_rows(i)
            wb.save(FILE)
            print("🗑️ Student Deleted\n")
            return

    print("❌ Student Not Found\n")

# ---------------- VIEW STUDENTS ----------------
def view_students():
    wb = load_workbook(FILE)
    ws = wb.active

    print("\n--- Student Records ---")
    for row in ws.iter_rows(values_only=True):
        print(row)
    print()

# ---------------- MAIN MENU ----------------
while True:
    print("1. Add Student")
    print("2. Search Student")
    print("3. Update Student")
    print("4. Delete Student")
    print("5. View Students")
    print("6. Exit")

    choice = input("Choose option: ")

    if choice == "1":
        add_student()
    elif choice == "2":
        search_student()
    elif choice == "3":
        update_student()
    elif choice == "4":
        delete_student()
    elif choice == "5":
        view_students()
    elif choice == "6":
        break
    else:
        print("❌ Invalid Choice\n")
