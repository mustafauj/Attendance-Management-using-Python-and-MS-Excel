import openpyxl
import os
from openpyxl.styles import PatternFill, Font
from datetime import datetime
from tkinter import *
from tkinter import messagebox
from tkinter.simpledialog import askstring

root = Tk()
root.title("Attendance Management System")
root.geometry("600x400")
root.config(bg="#f0f8ff")

def create_button(text, command, bg_color, fg_color):
    return Button(root, text=text, command=command, bg=bg_color, fg=fg_color, font=("Arial", 12, "bold"), padx=10, pady=5)

def create_label(text, bg_color, fg_color):
    return Label(root, text=text, bg=bg_color, fg=fg_color, font=("Arial", 14, "bold"))

def add_class():
    _class = askstring("Add Class", "Enter the name of your class (Eg: FYIT): ").upper()
    file_name = f'{_class}.xlsx'

    if os.path.exists(file_name):
        ans = messagebox.askyesno("Class Exists", f"Class {_class} already exists. Overwrite?")
        if not ans:
            messagebox.showinfo("Operation Aborted", "No changes made.")
            return

    no_of_students = int(askstring("Number of Students", f"Enter the number of students in {_class}: "))
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Student List"

    if sheet.max_row == 1:
        sheet['A1'] = 'Name'
        sheet['B1'] = 'Roll No'

    for student_number in range(1, no_of_students + 1):
        student_name = askstring("Student Name", f"Enter the name for Student {student_number}: ")
        roll_number = student_number
        empty_row = sheet.max_row + 1
        sheet.cell(row=empty_row, column=1, value=student_name)
        sheet.cell(row=empty_row, column=2, value=roll_number)

    wb.save(file_name)
    messagebox.showinfo("Success", f"Data for {_class} saved to {file_name}")

def mark_attendance():
    _class = askstring("Class", "Enter the name of your class (Eg: FYIT): ").upper()
    file_name = f'{_class}.xlsx'

    try:
        wb = openpyxl.load_workbook(file_name)
        sheet_names = wb.sheetnames

        if len(sheet_names) == 1:  
            messagebox.showwarning("No Subjects", f"No subjects found for {_class}. Add subjects first.")
            return

        selected_subject = StringVar()
        subject_popup = Toplevel(root)
        subject_popup.title("Select Subject")
        subject_popup.config(bg="#faebd7") 
        Label(subject_popup, text="Choose Subject", bg="#faebd7", fg="black").pack()

        for subject in sheet_names:
            if subject != "Student List": 
                Radiobutton(subject_popup, text=subject, variable=selected_subject, value=subject, bg="#faebd7", fg="blue").pack(anchor=W)

        def submit_subject():
            subject_name = selected_subject.get()
            if subject_name:
                subject_popup.destroy()
                current_datetime = get_valid_datetime_input()
                sheet = wb[subject_name]

                col_to_update = is_duplicate_datetime(sheet, current_datetime)
                if col_to_update is not None:
                    messagebox.showerror("Duplicate Entry", f"Attendance for {current_datetime} already marked.")
                    return

                is_holiday = askstring("Holiday?", f"Is {current_datetime} a holiday? (YES/NO): ").upper()

                new_column = sheet.max_column + 1
                sheet.cell(row=1, column=new_column, value=current_datetime)

                for row in range(2, sheet.max_row + 1):
                    if is_holiday == 'YES':
                        sheet.cell(row=row, column=new_column, value='H')
                        sheet.cell(row=row, column=new_column).fill = PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid')
                    else:
                        sheet.cell(row=row, column=new_column, value='P')
                        sheet.cell(row=row, column=new_column).font = Font(color='0000FF')

                if is_holiday != 'YES':
                    roll_numbers_to_mark_A = askstring("Absent Roll Numbers", f"Enter roll numbers (Eg-4,25,8):")
                    roll_numbers_to_mark_A = [int(roll.strip()) for roll in roll_numbers_to_mark_A.split(',')]

                    for row in range(2, sheet.max_row + 1):
                        roll_number = sheet.cell(row=row, column=2).value
                        if roll_number in roll_numbers_to_mark_A:
                            sheet.cell(row=row, column=new_column, value='A')
                            sheet.cell(row=row, column=new_column).fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')

                wb.save(file_name)
                messagebox.showinfo("Success", f"Attendance marked for {current_datetime} in {subject_name}.")

        Button(subject_popup, text="Submit", command=submit_subject, bg="green", fg="white").pack()

    except Exception as e:
        messagebox.showerror("Error", f"Failed to load workbook {_class}: {e}")

def add_subject():
    _class = askstring("Class", "Enter the name of your class (Eg: FYIT): ").upper()
    subject_name = askstring("Subject", "Enter the subject name: ").upper()
    file_name = f'{_class}.xlsx'

    try:
        wb = openpyxl.load_workbook(file_name)
        sheet_names = wb.sheetnames

        if subject_name in sheet_names:
            ans = messagebox.askyesno("Subject Exists", f"Subject {subject_name} already exists. Overwrite?")
            if not ans:
                messagebox.showinfo("Operation Aborted", "No changes made.")
                return

        if subject_name not in sheet_names:
            subject_sheet = wb.create_sheet(title=subject_name)

        student_list_sheet = wb["Student List"]
        for row in range(1, student_list_sheet.max_row + 1):
            student_name = student_list_sheet.cell(row=row, column=1).value
            roll_number = student_list_sheet.cell(row=row, column=2).value
            subject_sheet.cell(row=row, column=1, value=student_name)
            subject_sheet.cell(row=row, column=2, value=roll_number)

        wb.save(file_name)
        messagebox.showinfo("Success", f"Subject {subject_name} added to {_class}.")

    except Exception as e:
        messagebox.showerror("Error", f"Failed to load workbook {_class}: {e}")

def delete_class():
    _class = askstring("Delete Class", "Enter the class name (Eg: FYIT): ").upper()
    file_name = f'{_class}.xlsx'

    if os.path.exists(file_name):
        os.remove(file_name)
        messagebox.showinfo("Success", f"Class {_class} deleted.")
    else:
        messagebox.showerror("Error", f"Class {_class} not found.")

def change_attendance():
    _class = askstring("Change Attendance", "Enter the name of your class (Eg: FYIT): ").upper()
    file_name = f'{_class}.xlsx'

    try:
        wb = openpyxl.load_workbook(file_name)
        sheet_names = wb.sheetnames

        if len(sheet_names) == 1:  # Only "Student List" sheet present, no subjects
            messagebox.showwarning("No Subjects", f"No subjects found for {_class}. Add subjects first.")
            return

        selected_subject = StringVar()
        subject_popup = Toplevel(root)
        subject_popup.title("Select Subject")
        subject_popup.config(bg="#faebd7")  # Light peach background
        Label(subject_popup, text="Choose Subject", bg="#faebd7", fg="black").pack()

        for subject in sheet_names:
            if subject != "Student List":
                Radiobutton(subject_popup, text=subject, variable=selected_subject, value=subject, bg="#faebd7", fg="blue").pack(anchor=W)

        def submit_subject():
            subject_name = selected_subject.get()
            if subject_name:
                subject_popup.destroy()
                sheet = wb[subject_name]

                marked_dates = [sheet.cell(row=1, column=col).value for col in range(3, sheet.max_column + 1)]
                if not marked_dates:
                    messagebox.showwarning("No Attendance", "No attendance records found for this subject.")
                    return

                change_datetime = askstring("Change Attendance", "Enter the date and time to change (YYYY-MM-DD HH:MM):")

                if change_datetime not in marked_dates:
                    messagebox.showerror("Not Found", f"No attendance marked for {change_datetime}.")
                    return

                col_to_update = marked_dates.index(change_datetime) + 3

                roll_number = int(askstring("Roll Number", "Enter the roll number: "))
                attendance_status = askstring("Attendance Status", "Enter the new status (P for Present, A for Absent, H for Holiday): ").upper()

                roll_numbers_in_sheet = [sheet.cell(row=row, column=2).value for row in range(2, sheet.max_row + 1)]
                if roll_number in roll_numbers_in_sheet:
                    row_to_update = roll_numbers_in_sheet.index(roll_number) + 2

                    if attendance_status == 'H':
                        sheet.cell(row=row_to_update, column=col_to_update, value='H')
                        sheet.cell(row=row_to_update, column=col_to_update).font = Font(color='000000')
                        sheet.cell(row=row_to_update, column=col_to_update).fill = PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid')
                    elif attendance_status == 'A':
                        sheet.cell(row=row_to_update, column=col_to_update, value='A')
                        sheet.cell(row=row_to_update, column=col_to_update).fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
                    elif attendance_status == 'P':
                        sheet.cell(row=row_to_update, column=col_to_update, value='P')
                        sheet.cell(row=row_to_update, column=col_to_update).font = Font(color='0000FF')
                        sheet.cell(row=row_to_update, column=col_to_update).fill = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')

                    wb.save(file_name)
                    messagebox.showinfo("Success", f"Attendance for roll number {roll_number} on {change_datetime} updated.")
                else:
                    messagebox.showerror("Error", f"Roll number {roll_number} not found.")
        
        Button(subject_popup, text="Submit", command=submit_subject, bg="green", fg="white").pack()

    except Exception as e:
        messagebox.showerror("Error", f"Failed to load workbook {_class}: {e}")


create_button("Add Class", add_class, "#4682b4", "white").pack(pady=10)  
create_button("Mark Attendance", mark_attendance, "#32cd32", "white").pack(pady=10)  
create_button("Add Subject", add_subject, "#ff4500", "white").pack(pady=10)  
create_button("Delete Class", delete_class, "#ff6347", "white").pack(pady=10)  
create_button("Change Attendance", change_attendance, "#9370db", "white").pack(pady=10) 

root.mainloop()
