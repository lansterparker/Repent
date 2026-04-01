import tkinter as tk
from tkinter import messagebox, filedialog
import openpyxl

class ReportCardEditor:
    def __init__(self, master):
        self.master = master
        self.master.title("Repent")
        
        # Labels and Entry fields
        self.range_label = tk.Label(master, text="Cell Range (colon(:) separated):")
        self.range_label.grid(row=0, column=0)
        
        self.range_entry = tk.Entry(master, width=20)
        self.range_entry.grid(row=0, column=1)
        self.range_entry.focus_set()  # Set focus on the first textbox
        
        self.mark_label = tk.Label(master, text="New Marks (comma-separated):")
        self.mark_label.grid(row=1, column=0)
        
        self.mark_entry = tk.Entry(master, width=50)
        self.mark_entry.grid(row=1, column=1)
        
        self.max_marks_label = tk.Label(master, text="Max Marks:")
        self.max_marks_label.grid(row=2, column=0)
        
        self.max_marks_entry = tk.Entry(master, width=20)
        self.max_marks_entry.grid(row=2, column=1)
        
        self.file_label = tk.Label(master, text="Excel File:")
        self.file_label.grid(row=3, column=0)
        
        self.file_entry = tk.Entry(master, width=50)
        self.file_entry.grid(row=3, column=1)
        
        self.browse_button = tk.Button(master, text="Browse", command=self.browse_file)
        self.browse_button.grid(row=3, column=2)
        
        self.submit_button = tk.Button(master, text="Submit", command=self.update_marks)
        self.submit_button.grid(row=4, column=1)

        # Bind the Enter key to navigate through the text boxes
        self.master.bind('<Return>', self.navigate_entries)

    def browse_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        self.file_entry.delete(0, tk.END)
        self.file_entry.insert(0, file_path)
        self.file_entry.focus_set()  # Set focus back to file entry

    def update_marks(self):
        file_path = self.file_entry.get()
        cell_range = self.range_entry.get()
        new_marks = self.mark_entry.get().split(',')
        max_marks = self.max_marks_entry.get()
        
        try:
            # Validate max marks
            if not max_marks.isdigit() or int(max_marks) <= 0:
                raise ValueError("Max marks must be a positive integer.")
            max_marks = int(max_marks)

            # Load the workbook and select the active sheet
            workbook = openpyxl.load_workbook(file_path)
            sheet = workbook.active
            
            # Parse the cell range
            start_cell, end_cell = cell_range.split(':')
            start_row = int(start_cell[1:])
            end_row = int(end_cell[1:])
            start_col = openpyxl.utils.cell.column_index_from_string(start_cell[0])
            end_col = openpyxl.utils.cell.column_index_from_string(end_cell[0])
            
            # Check for existing data and confirm overwrite
            overwrite_confirmed = False
            for row in range(start_row, end_row + 1):
                for col in range(start_col, end_col + 1):
                    if sheet.cell(row=row, column=col).value is not None:
                        if not overwrite_confirmed:
                            overwrite_confirmed = messagebox.askyesno("Confirm Overwrite", f"Cell {sheet.cell(row=row, column=col).coordinate} already has data. Do you want to overwrite it?")
                        if not overwrite_confirmed:
                            return
            
            # Update the marks in the specified range
            for row in range(start_row, end_row + 1):
                for col in range(start_col, end_col + 1):
                    if new_marks:
                        mark = int(new_marks.pop(0).strip())
                        if mark > max_marks:
                            raise ValueError(f"Entered mark {mark} exceeds max marks {max_marks}.")
                        sheet.cell(row=row, column=col, value=mark)
            
            # Save the workbook
            workbook.save(file_path)
            messagebox.showinfo("Success", "Marks updated successfully!")
        
        except FileNotFoundError:
            messagebox.showerror("Error", "The specified file was not found.")
        except ValueError as ve:
            messagebox.showerror("Error", str(ve))
        except Exception as e:
            messagebox.showerror("Error", f"An unexpected error occurred: {e}")

    def navigate_entries(self, event):
        widget = self.master.focus_get()
        if widget == self.range_entry:
            self.mark_entry.focus_set()
        elif widget == self.mark_entry:
            self.max_marks_entry.focus_set()
        elif widget == self.max_marks_entry:
            self.file_entry.focus_set()
            self.browse_file()  # Trigger browse action
        elif widget == self.file_entry:
            self.submit_button.invoke()  # Trigger submit action

if __name__ == "__main__":
    root = tk.Tk()
    app = ReportCardEditor(root)
    root.mainloop()
