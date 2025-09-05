import tkinter as tk
from tkinter import ttk, messagebox
import os
import csv
from datetime import datetime


class BCCDataEntryApp:
    def __init__(self, root):
        self.root = root
        self.csv_file_path = "BCC.csv"

        # --- Form Setup ---
        self.root.title("BCC Statement of Account Entry (2025-26) - Python")
        self.root.geometry("800x530")
        self.root.resizable(False, False)

        # Style configuration
        style = ttk.Style()
        style.configure("TLabel", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 9))
        style.configure("TEntry", font=("Segoe UI", 9))
        style.configure("TLabelFrame.Label", font=("Segoe UI", 9, "bold"))

        self.create_widgets()
        self.check_for_file()

    def check_for_file(self):
        """Checks if the CSV file exists and creates it with a header if it doesn't."""
        self.status_var.set(
            f"Ready. Saving data to: {os.path.abspath(self.csv_file_path)}")
        self.status_label.config(foreground="gray")

        if not os.path.exists(self.csv_file_path):
            try:
                header = [
                    "Date", "Particulars", "R/V", "Receipts (Dr)", "Payments (Cr)", "Balance",
                    "Receipts (Dr)", "Payments (Cr)", "Balance", "JEDDAH", "DAMMAM", "RIYADH",
                    "QATAR", "UAE", "BELVAI", "Total Collection 2023", "Ramadan Kit",
                    "Urdu School Fees", "Membership", "General Fund", "General Expenses", "Education"
                ]
                with open(self.csv_file_path, 'w', newline='', encoding='utf-8') as f:
                    writer = csv.writer(f)
                    writer.writerow(header)
                self.status_var.set(
                    f"Created new file: {os.path.abspath(self.csv_file_path)}")
                self.status_label.config(foreground="green")
            except IOError as e:
                messagebox.showerror(
                    "File Error", f"Could not create the data file: {e}")

    def create_widgets(self):
        """Creates and places all the UI widgets on the main window."""
        # --- Input Controls ---

        # GroupBox for Basic Info
        gb_basic_info = ttk.LabelFrame(self.root, text="Transaction Details")
        gb_basic_info.place(x=15, y=15, width=770, height=60)
        self.txt_date = self._add_label_and_entry(
            "Date:", 20, 10, gb_basic_info)
        self.txt_particulars = self._add_label_and_entry(
            "Particulars:", 250, 10, gb_basic_info)
        self.txt_rv = self._add_label_and_entry(
            "R/V #:", 480, 10, gb_basic_info)

        # GroupBox for Cash & Bank Books
        gb_books = ttk.LabelFrame(self.root, text="Cash & Bank Books")
        gb_books.place(x=15, y=85, width=770, height=90)
        self.txt_cash_receipts = self._add_label_and_entry(
            "Cash Receipts:", 20, 10, gb_books)
        self.txt_cash_payments = self._add_label_and_entry(
            "Cash Payments:", 250, 10, gb_books)
        self.txt_bank_receipts = self._add_label_and_entry(
            "Bank Receipts:", 20, 40, gb_books)
        self.txt_bank_payments = self._add_label_and_entry(
            "Bank Payments:", 250, 40, gb_books)

        # GroupBox for Unitwise Collection
        gb_units = ttk.LabelFrame(self.root, text="Unitwise Collection")
        gb_units.place(x=15, y=185, width=770, height=90)
        self.txt_jeddah = self._add_label_and_entry(
            "Jeddah:", 20, 10, gb_units)
        self.txt_dammam = self._add_label_and_entry(
            "Dammam:", 250, 10, gb_units)
        self.txt_riyadh = self._add_label_and_entry(
            "Riyadh:", 480, 10, gb_units)
        self.txt_qatar = self._add_label_and_entry("Qatar:", 20, 40, gb_units)
        self.txt_uae = self._add_label_and_entry("UAE:", 250, 40, gb_units)
        self.txt_belvai = self._add_label_and_entry(
            "Belvai:", 480, 40, gb_units)

        # GroupBox for Other Categories
        gb_other = ttk.LabelFrame(self.root, text="Other Categories")
        gb_other.place(x=15, y=285, width=770, height=120)
        self.txt_ramadan = self._add_label_and_entry(
            "Ramadan Kit:", 20, 10, gb_other)
        self.txt_urdu_school = self._add_label_and_entry(
            "Urdu School Fees:", 250, 10, gb_other)
        self.txt_membership = self._add_label_and_entry(
            "Membership:", 480, 10, gb_other)
        self.txt_general_fund = self._add_label_and_entry(
            "General Fund:", 20, 40, gb_other)
        self.txt_general_expenses = self._add_label_and_entry(
            "General Expenses:", 250, 40, gb_other)
        self.txt_education = self._add_label_and_entry(
            "Education:", 480, 40, gb_other)

        # --- Save Button ---
        save_button = tk.Button(self.root, text="Save Entry to Excel File", command=self.save_entry,
                                font=("Segoe UI", 12, "bold"), bg="forestgreen", fg="white", relief="raised")
        save_button.place(x=275, y=420, width=250, height=40)

        # --- Status Label ---
        self.status_var = tk.StringVar(value="Initializing...")
        self.status_label = ttk.Label(
            self.root, textvariable=self.status_var, anchor="w")
        self.status_label.place(x=15, y=480, width=770, height=20)

        # Set default values
        self.txt_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.set_defaults_to_zero()

    def _add_label_and_entry(self, label_text, x, y, container):
        """Helper method to create a label and an entry widget."""
        label = ttk.Label(container, text=label_text)
        label.place(x=x, y=y)
        entry = ttk.Entry(container, width=20)
        entry.place(x=x + label.winfo_reqwidth() + 5, y=y)
        return entry

    def set_defaults_to_zero(self):
        """Sets all numeric entry fields to '0'."""
        numeric_fields = [
            self.txt_cash_receipts, self.txt_cash_payments, self.txt_bank_receipts,
            self.txt_bank_payments, self.txt_jeddah, self.txt_dammam, self.txt_riyadh,
            self.txt_qatar, self.txt_uae, self.txt_belvai, self.txt_ramadan,
            self.txt_urdu_school, self.txt_membership, self.txt_general_fund,
            self.txt_general_expenses, self.txt_education
        ]
        for field in numeric_fields:
            field.delete(0, tk.END)
            field.insert(0, "0")

    def save_entry(self):
        """Gathers data, formats it, and appends it to the CSV file."""
        try:
            # Gather data from all fields
            data_row = [
                self.txt_date.get(),
                self.txt_particulars.get(),
                self.txt_rv.get(),
                self.parse_decimal(self.txt_cash_receipts.get()),
                self.parse_decimal(self.txt_cash_payments.get()),
                "0",  # Placeholder for Cash Balance
                self.parse_decimal(self.txt_bank_receipts.get()),
                self.parse_decimal(self.txt_bank_payments.get()),
                "0",  # Placeholder for Bank Balance
                self.parse_decimal(self.txt_jeddah.get()),
                self.parse_decimal(self.txt_dammam.get()),
                self.parse_decimal(self.txt_riyadh.get()),
                self.parse_decimal(self.txt_qatar.get()),
                self.parse_decimal(self.txt_uae.get()),
                self.parse_decimal(self.txt_belvai.get()),
                "0",  # Placeholder for Total Collection 2023
                self.parse_decimal(self.txt_ramadan.get()),
                self.parse_decimal(self.txt_urdu_school.get()),
                self.parse_decimal(self.txt_membership.get()),
                self.parse_decimal(self.txt_general_fund.get()),
                self.parse_decimal(self.txt_general_expenses.get()),
                self.parse_decimal(self.txt_education.get())
            ]

            # Append to the CSV file
            with open(self.csv_file_path, 'a', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(data_row)

            # Update status and clear fields for next entry
            self.status_var.set(
                f"Successfully saved entry at {datetime.now().strftime('%H:%M:%S')}")
            self.status_label.config(foreground="green")

            self.txt_particulars.delete(0, tk.END)
            self.txt_rv.delete(0, tk.END)
            self.set_defaults_to_zero()
            self.txt_particulars.focus_set()

        except Exception as e:
            self.status_var.set("Error saving data. Please check values.")
            self.status_label.config(foreground="red")
            messagebox.showerror("Error", f"Could not save the data: {e}")

    def parse_decimal(self, value):
        """Safely converts a string to a decimal-like string, defaulting to '0'."""
        try:
            float(value)
            return value
        except (ValueError, TypeError):
            return "0"


if __name__ == "__main__":
    root = tk.Tk()
    app = BCCDataEntryApp(root)
    root.mainloop()
