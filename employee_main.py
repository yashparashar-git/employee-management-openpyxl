"""Employee Management System using Python and openpyxl."""
import os
import re
from datetime import datetime

import openpyxl as op
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

try:
    import msvcrt as mv          
except ImportError:
    mv = None                  

FILENAME = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Employee.xlsx")


HRA_RATE = 0.20     
DA_RATE = 0.10     
PF_RATE = 0.12    

DEPARTMENTS = ["HR", "IT", "Sales", "Finance", "Marketing", "Operations"]
HEADINGS = ["EMP_ID", "NAME", "DEPARTMENT", "DESIGNATION", "CITY", "EMAIL",
            "PHONE", "BASIC_SALARY", "JOIN_DATE"]
WIDTHS = [12, 22, 14, 22, 14, 28, 14, 15, 13]


# ---------------- Excel setup ----------------
def style_header(ws, widths):
    for i, width in enumerate(widths, start=1):
        cell = ws.cell(1, i)
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        ws.column_dimensions[cell.column_letter].width = width
    ws.freeze_panes = "A2"


def create_workbook():
    wb = op.Workbook()
    emp = wb.active
    emp.title = "Employees"
    emp.append(HEADINGS)
    style_header(emp, WIDTHS)
    dv = DataValidation(type="list", formula1='"' + ",".join(DEPARTMENTS) + '"')
    emp.add_data_validation(dv)
    dv.add("C2:C1000")

    att = wb.create_sheet("Attendance")
    att.append(["EMP_ID", "DATE", "STATUS"])
    style_header(att, [12, 14, 12])

    old = wb.create_sheet("Left_Employees")
    old.append(HEADINGS + ["LEFT_ON"])
    style_header(old, WIDTHS + [13])

    summary = wb.create_sheet("Summary")
    summary.append(["DEPARTMENT", "EMPLOYEES", "TOTAL_BASIC"])
    for r, dept in enumerate(DEPARTMENTS, start=2):
        summary.append([dept,
                        f"=COUNTIF(Employees!$C$2:$C$1000,A{r})",
                        f"=SUMIF(Employees!$C$2:$C$1000,A{r},Employees!$H$2:$H$1000)"])
    last = len(DEPARTMENTS) + 1
    summary.append(["TOTAL", f"=SUM(B2:B{last})", f"=SUM(C2:C{last})"])
    for r in range(2, last + 2):
        summary.cell(r, 3).number_format = "#,##0"
        for c in range(1, 4):
            summary.cell(r, c).font = Font(name="Arial", bold=(r == last + 1))
    style_header(summary, [18, 14, 16])

    info = wb.create_sheet("RECORD_INFO")
    info.append(["LAST_ID"])
    info.append([1000])
    style_header(info, [12])
    wb.save(FILENAME)


def load():
    if not os.path.exists(FILENAME):
        create_workbook()
    return op.load_workbook(FILENAME)


def save(wb):
    try:
        wb.save(FILENAME)
        return True
    except PermissionError:
        print("\nCould not save. Close Employee.xlsx in Excel and try again.")
        return False


# ---------------- Helpers ----------------
def clear():
    os.system("cls" if os.name == "nt" else "clear")


def get_key():
    if mv:
        return mv.getch().decode(errors="ignore").lower()
    return input().strip().lower()[:1]


def ask(label, check, error):
    while True:
        value = input(f"{label} -- ").strip()
        if value and not value.startswith("=") and check(value):
            return value
        print(error)


def ask_name():
    return ask("Name", lambda v: all(c.isalpha() or c in " ." for c in v),
               "Use letters only.").title()


def ask_department():
    for i, dept in enumerate(DEPARTMENTS, start=1):
        print(f"  {i}. {dept}")
    valid = [str(i) for i in range(1, len(DEPARTMENTS) + 1)]
    choice = ask("Department number", lambda v: v in valid, "Pick a number from the list.")
    return DEPARTMENTS[int(choice) - 1]


def ask_designation():
    return ask("Designation", lambda v: True, "Designation is required.")


def ask_city():
    return ask("City", lambda v: True, "City is required.").title()


def ask_email():
    return ask("Email", lambda v: re.fullmatch(r"[\w.+-]+@[\w-]+(\.[\w-]+)+", v),
               "Enter a valid email, like name@gmail.com").lower()


def ask_phone():
    return ask("Phone (10 digits)", lambda v: re.fullmatch(r"\d{10}", v),
               "Phone number must be exactly 10 digits.")


def ask_salary():
    return int(ask("Basic monthly salary", lambda v: re.fullmatch(r"[1-9]\d{0,7}", v),
                   "Enter a whole number greater than 0."))


def find_row(ws, emp_id):
    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).value == emp_id:
            return row
    return None


def ask_employee(ws):
    emp_id = input("Enter Employee ID (e.g. EMP1001) -- ").strip().upper()
    row = find_row(ws, emp_id)
    if row is None:
        print("Record not found.")
    return row


def email_exists(ws, email, skip_row=None):
    return any(ws.cell(r, 6).value == email
               for r in range(2, ws.max_row + 1) if r != skip_row)


def show_table(rows):
    if not rows:
        print("No records found.")
        return
    fmt = "{:<10}{:<20}{:<12}{:<20}{:<12}{:<28}{:<12}{:>10}  {:<10}"
    print(fmt.format("EMP_ID", "NAME", "DEPT", "DESIGNATION", "CITY",
                     "EMAIL", "PHONE", "BASIC", "JOINED"))
    print("-" * 136)
    for row in rows:
        print(fmt.format(*["" if v is None else str(v) for v in row[:9]]))
    print(f"\nTotal: {len(rows)}")


def employees(ws):
    return [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]


# ---------------- Modules ----------------
def add_employee(wb):
    ws, info = wb["Employees"], wb["RECORD_INFO"]
    new_id = info["A2"].value + 1
    emp_id = f"EMP{new_id}"
    print(f"Employee ID -- {emp_id}")
    name = ask_name()
    dept = ask_department()
    designation = ask_designation()
    city = ask_city()
    email = ask_email()
    while email_exists(ws, email):
        print("This email is already used.")
        email = ask_email()
    phone = ask_phone()
    salary = ask_salary()
    ws.append([emp_id, name, dept, designation, city, email, phone, salary,
               datetime.now().strftime("%d-%m-%Y")])
    for cell in ws[ws.max_row]:
        cell.font = Font(name="Arial")
    ws.cell(ws.max_row, 8).number_format = "#,##0"
    info["A2"] = new_id
    if save(wb):
        print("\nEmployee added successfully.")


def show_employees(wb):
    print("1. Sort by ID   2. Sort by Name   3. Sort by Salary (high to low)")
    choice = get_key()
    rows = employees(wb["Employees"])
    if choice == "2":
        rows.sort(key=lambda r: str(r[1]).lower())
    elif choice == "3":
        rows.sort(key=lambda r: r[7] or 0, reverse=True)
    show_table(rows)


def search_employee(wb):
    text = input("Enter ID, name, department or city -- ").strip().lower()
    if not text:
        print("Nothing to search.")
        return
    show_table([r for r in employees(wb["Employees"])
                if any(text in str(r[i]).lower() for i in (0, 1, 2, 4))])


def modify_employee(wb):
    ws = wb["Employees"]
    row = ask_employee(ws)
    if row is None:
        return
    show_table([[c.value for c in ws[row]]])
    print("\n1. Name\n2. Department\n3. Designation\n4. City\n5. Email\n6. Phone\n7. Basic Salary")
    fields = {"1": (2, ask_name), "2": (3, ask_department), "3": (4, ask_designation),
              "4": (5, ask_city), "5": (6, ask_email), "6": (7, ask_phone),
              "7": (8, ask_salary)}
    choice = get_key()
    if choice not in fields:
        print("Nothing changed.")
        return
    column, question = fields[choice]
    value = question()
    if column == 6 and email_exists(ws, value, skip_row=row):
        print("This email is already used. Nothing changed.")
        return
    ws.cell(row, column).value = value
    if save(wb):
        print("\nRecord updated.")


def delete_employee(wb):
    ws = wb["Employees"]
    row = ask_employee(ws)
    if row is None:
        return
    values = [c.value for c in ws[row]]
    show_table([values])
    print("\nPress 1 to remove this employee, any other key to cancel.")
    if get_key() != "1":
        print("Cancelled.")
        return
    wb["Left_Employees"].append(values + [datetime.now().strftime("%d-%m-%Y")])
    ws.delete_rows(row)
    if save(wb):
        print("\nRemoved. A copy is kept in the Left_Employees sheet.")


def mark_attendance(wb):
    ws = wb["Employees"]
    row = ask_employee(ws)
    if row is None:
        return
    emp_id = ws.cell(row, 1).value
    print(f"{ws.cell(row, 2).value}: P = Present, A = Absent, L = Leave")
    status = {"p": "Present", "a": "Absent", "l": "Leave"}.get(get_key())
    if status is None:
        print("Invalid choice. Nothing saved.")
        return
    today = datetime.now().strftime("%d-%m-%Y")
    att = wb["Attendance"]
    for r in range(2, att.max_row + 1):
        if att.cell(r, 1).value == emp_id and att.cell(r, 2).value == today:
            att.cell(r, 3).value = status       # update today's entry
            break
    else:
        att.append([emp_id, today, status])
    if save(wb):
        print(f"\nAttendance marked: {status}")


def salary_slip(wb):
    ws = wb["Employees"]
    row = ask_employee(ws)
    if row is None:
        return
    emp_id, name, dept, post = [ws.cell(row, c).value for c in range(1, 5)]
    basic = ws.cell(row, 8).value or 0
    hra, da, pf = basic * HRA_RATE, basic * DA_RATE, basic * PF_RATE
    month = datetime.now().strftime("%m-%Y")
    present = sum(1 for r in wb["Attendance"].iter_rows(min_row=2, values_only=True)
                  if r[0] == emp_id and str(r[1]).endswith(month) and r[2] == "Present")
    print("\n" + "=" * 40)
    print(f"SALARY SLIP ({month})".center(40))
    print("=" * 40)
    print(f"ID          : {emp_id}\nName        : {name}\nDepartment  : {dept}\n"
          f"Designation : {post}\nDays present: {present}")
    print("-" * 40)
    print(f"{'Basic':<25}{basic:>15,.2f}")
    print(f"{'HRA':<25}{hra:>15,.2f}")
    print(f"{'DA':<25}{da:>15,.2f}")
    print(f"{'PF (deduction)':<25}{-pf:>15,.2f}")
    print("-" * 40)
    print(f"{'NET SALARY':<25}{basic + hra + da - pf:>15,.2f}")


def department_report(wb):
    rows = employees(wb["Employees"])
    print(f"{'DEPARTMENT':<15}{'EMPLOYEES':>10}{'TOTAL BASIC':>15}")
    print("-" * 40)
    for dept in DEPARTMENTS:
        salaries = [r[7] or 0 for r in rows if r[2] == dept]
        print(f"{dept:<15}{len(salaries):>10}{sum(salaries):>15,}")


# ---------------- Main menu ----------------
MENU = {
    "1": ("Add Employee", add_employee),
    "2": ("Show Employees", show_employees),
    "3": ("Search Employee", search_employee),
    "4": ("Modify Employee", modify_employee),
    "5": ("Delete Employee", delete_employee),
    "6": ("Mark Attendance", mark_attendance),
    "7": ("Salary Slip", salary_slip),
    "8": ("Department Report", department_report),
}


def main():
    while True:
        clear()
        print("===== Employee Management System =====")
        for key, (title, _) in MENU.items():
            print(f"{key}. {title}")
        print("0. Exit")
        choice = get_key()
        if choice == "0":
            break
        if choice in MENU:
            clear()
            title, action = MENU[choice]
            print(f"--- {title} ---\n")
            action(load())     
            print("\nPress any key to go to the menu...")
            get_key()


if __name__ == "__main__":
    main()
