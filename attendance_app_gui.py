import pandas as pd
import tkinter as tk
from tkinter import messagebox, simpledialog, filedialog, Toplevel, Label
from datetime import datetime
import os

# Load initial Excel file
def load_excel(filepath):
    try:
        df = pd.read_excel(filepath)
        df.fillna("", inplace=True)
        return df
    except Exception as e:
        messagebox.showerror("Error", f"Failed to load Excel file: {e}")
        return None

# Save updated Excel file
def save_excel(df, filepath, current_date):
    try:
        if current_date in df.columns:
            df[current_date] = df[current_date].apply(lambda x: 0 if x == "" else x)
        df.to_excel(filepath, index=False)
        print(f"[Auto-Save] Data saved to {filepath}")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to save Excel file: {e}")

# Find student by reginum or indexnum
def find_student(df, reginum_last5, indexnum_last5):
    if reginum_last5:
        matches = df[df['reginum'].astype(str).str[-5:] == reginum_last5]
        if not matches.empty:
            return matches
    if indexnum_last5:
        matches = df[df['indexnum'].astype(str).str[1:].str[-5:] == indexnum_last5]
        if not matches.empty:
            return matches
    return pd.DataFrame()

# Custom dialog to show large font name and wait for Enter key
def show_large_info(title, message):
    dialog = Toplevel()
    dialog.title(title)
    dialog.geometry("600x150")
    label = Label(dialog, text=message, font=("Arial", 20), wraplength=550, justify="center")
    label.pack(expand=True, fill="both", padx=20, pady=20)

    # Bind Enter key to close
    dialog.bind("<Return>", lambda event: dialog.destroy())

    # Auto-close after 2 seconds
    dialog.after(2000, dialog.destroy)

    dialog.focus_set()



# Attendance App class
class AttendanceApp:
    def __init__(self, root, df, filepath):
        self.df = df
        self.filepath = filepath
        self.root = root
        self.root.title("Attendance Marker")
        self.root.geometry("1000x400")

        self.date_str = tk.StringVar()
        default_font = ("Arial", 14)

        # Date Entry
        tk.Label(root, text="Date (YYYY-MM-DD):", font=default_font).grid(row=0, column=0, padx=10, pady=10)
        self.date_entry = tk.Entry(root, textvariable=self.date_str, width=20, font=default_font)
        self.date_entry.grid(row=0, column=1, padx=10, pady=10)
        self.date_entry.bind("<Return>", lambda event: self.set_date())
        tk.Button(root, text="Set Date", command=self.set_date, width=15, font=default_font).grid(row=0, column=2, padx=10, pady=10)

        # Reginum Entry
        tk.Label(root, text="Last 5 digits of Reginum:", font=default_font).grid(row=1, column=0, padx=10, pady=10)
        self.reginum_entry = tk.Entry(root, width=20, font=default_font)
        self.reginum_entry.grid(row=1, column=1, padx=10, pady=10)
        self.reginum_entry.bind("<Return>", lambda event: self.mark_present())

        # Indexnum Entry
        tk.Label(root, text="Last 5 digits of Indexnum:", font=default_font).grid(row=2, column=0, padx=10, pady=10)
        self.indexnum_entry = tk.Entry(root, width=20, font=default_font)
        self.indexnum_entry.grid(row=2, column=1, padx=10, pady=10)
        self.indexnum_entry.bind("<Return>", lambda event: self.mark_present())


        # Mark Present Button
        tk.Button(root, text="Mark Present", command=self.mark_present, width=15, font=default_font).grid(row=1, column=2, rowspan=2, padx=10, pady=10)

        # Navigation Buttons
        tk.Button(root, text="Next Day", command=self.next_day, width=15, font=default_font).grid(row=3, column=0, padx=10, pady=10)
        tk.Button(root, text="Save", command=self.save, width=15, font=default_font).grid(row=3, column=2, padx=10, pady=10)

        # Start auto-save every 5 minutes
        self.auto_save_interval_ms = 5 * 60 * 1000  # 5 minutes in milliseconds
        self.root.after(self.auto_save_interval_ms, self.auto_save)

    def set_date(self):
        self.current_date = self.date_str.get().strip()
        if not self.current_date:
            messagebox.showwarning("Invalid Date", "Please enter a valid date.")
            return

        if self.current_date not in self.df.columns:
            self.df[self.current_date] = ""
        messagebox.showinfo("Date Set", f"Date set to {self.current_date}")

    def mark_present(self):
        if not hasattr(self, 'current_date'):
            messagebox.showwarning("Date Not Set", "Please set a date first.")
            return

        reginum_last5 = self.reginum_entry.get().strip()
        indexnum_last5 = self.indexnum_entry.get().strip()

        if not reginum_last5 and not indexnum_last5:
            messagebox.showwarning("Input Required", "Please enter either Reginum or Indexnum.")
            return

        matches = find_student(self.df, reginum_last5, indexnum_last5)

        if matches.empty:
            messagebox.showwarning("Not Found", "No matching student found.")
            return

        idx = matches.index[0]
        name = self.df.at[idx, 'name']
        self.df.at[idx, self.current_date] = 1
        show_large_info("Marked Present", f"Marked present: {name}")
        self.reginum_entry.delete(0, tk.END)
        self.indexnum_entry.delete(0, tk.END)

    def next_day(self):
        if not hasattr(self, 'current_date'):
            messagebox.showwarning("Date Not Set", "Please set a date first.")
            return

        self.df[self.current_date] = self.df[self.current_date].apply(lambda x: 0 if x == "" else x)
        new_date = simpledialog.askstring("Next Date", "Enter next date (YYYY-MM-DD):")
        if new_date:
            self.date_str.set(new_date)
            self.set_date()

    def save(self):
        if not hasattr(self, 'current_date'):
            messagebox.showwarning("Date Not Set", "Please set a date first.")
            return
        save_excel(self.df, self.filepath, self.current_date)

    def auto_save(self):
        if hasattr(self, 'current_date'):
            save_excel(self.df, self.filepath, self.current_date)
        self.root.after(self.auto_save_interval_ms, self.auto_save)

# Run the GUI app
if __name__ == "__main__":
    root = tk.Tk()
    filepath = filedialog.askopenfilename(title="Select Attendance Excel File", filetypes=[("Excel files", "*.xlsx")])
    if filepath:
        df = load_excel(filepath)
        if df is not None:
            app = AttendanceApp(root, df, filepath)
            root.mainloop()
