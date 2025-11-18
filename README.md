import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os
import threading
import math
import re
import zipfile
from datetime import datetime
from tkinterdnd2 import DND_FILES, TkinterDnD

# -----------------------
# Helper Utilities
# -----------------------
def sanitize_filename(name: str) -> str:
    """Make string safe for filenames."""
    if name is None:
        return "empty"
    name = str(name)
    name = re.sub(r'[\\/:"*?<>|]+', '_', name)
    name = name.strip()
    if name == "":
        return "empty"
    return name[:120]

def unique_path(folder: str, basename: str, ext: str) -> str:
    """Return a non-colliding file path."""
    base = os.path.join(folder, f"{basename}{ext}")
    if not os.path.exists(base):
        return base
    counter = 1
    while True:
        candidate = os.path.join(folder, f"{basename}_{counter}{ext}")
        if not os.path.exists(candidate):
            return candidate
        counter += 1

def timestamp():
    return datetime.now().strftime("%H:%M:%S")

# -----------------------
# Worker function
# -----------------------
def split_worker(files, output_folder, mode, save_as_csv, zip_files, log_cb, progress_cb, done_cb):
    total_tasks = 0
    tasks = []

    try:
        # Build tasks
        for file_path in files:
            sheets = pd.read_excel(file_path, sheet_name=None, engine='openpyxl')
            for sheet_name, df in sheets.items():
                safe_sheet = sanitize_filename(sheet_name)
                if mode == "by_sheet":
                    tasks.append((file_path, safe_sheet, df.copy()))
                else:
                    for col in df.columns:
                        safe_col = sanitize_filename(col)
                        if mode == "by_column":
                            tasks.append((file_path, f"{safe_sheet}__{safe_col}", df[[col]].copy()))
                        elif mode == "by_value":
                            unique_vals = df[col].dropna().unique().tolist()
                            if df[col].isna().any():
                                unique_vals.append(float('nan'))
                            for val in unique_vals:
                                safe_val = sanitize_filename(val if not (isinstance(val, float) and math.isnan(val)) else "NaN")
                                filtered = df[df[col]==val].copy() if not (isinstance(val, float) and math.isnan(val)) else df[df[col].isna()].copy()
                                tasks.append((file_path, f"{safe_sheet}__{safe_col}__{safe_val}", filtered))
        total_tasks = len(tasks)
        log_cb(f"[{timestamp()}] Total tasks: {total_tasks}")

        if total_tasks == 0:
            done_cb(False, "No output files generated.")
            return

        completed = 0
        saved_files = []

        for file_path, fname, dataframe in tasks:
            ext = ".csv" if save_as_csv else ".xlsx"
            out_folder = output_folder or os.path.join(os.path.dirname(file_path), "split_output")
            os.makedirs(out_folder, exist_ok=True)
            path = unique_path(out_folder, fname, ext)
            try:
                if save_as_csv:
                    dataframe.to_csv(path, index=False, encoding='utf-8-sig')
                else:
                    dataframe.to_excel(path, index=False)
                saved_files.append(path)
                log_cb(f"[{timestamp()}] Saved: {os.path.basename(path)} ({len(dataframe)} rows)")
            except Exception as e:
                log_cb(f"[{timestamp()}] Failed to save {os.path.basename(path)}: {e}")
            completed += 1
            progress_cb(completed, total_tasks)

        # Optional ZIP
        if zip_files and saved_files:
            zip_path = os.path.join(out_folder, "split_files.zip")
            with zipfile.ZipFile(zip_path, 'w') as zipf:
                for f in saved_files:
                    zipf.write(f, os.path.basename(f))
            log_cb(f"[{timestamp()}] All files zipped: {zip_path}")

        done_cb(True, f"Completed: {completed} files saved.")

    except Exception as e:
        done_cb(False, f"Error: {e}")

# -----------------------
# Main GUI Class
# -----------------------
class ExcelSplitterApp(TkinterDnD.Tk, ctk.CTk):
    def __init__(self):
        TkinterDnD.Tk.__init__(self)
        ctk.CTk.__init__(self)

        self.title("Excel Splitter")
        self.geometry("800x550")

        # Header
        header = ctk.CTkLabel(self, text="ROBUST EXCEL SPLITTER", fg_color="#0078FF", text_color="white",
                              font=ctk.CTkFont(size=20, weight="bold"))
        header.pack(fill="x", pady=(10,5))

        # File Selection Frame
        self.file_frame = ctk.CTkFrame(self)
        self.file_frame.pack(fill="x", padx=20, pady=5)

        self.files = []
        self.file_listbox = tk.Listbox(self.file_frame, height=4)
        self.file_listbox.pack(side="left", fill="both", expand=True, padx=(5,0), pady=5)
        scrollbar = tk.Scrollbar(self.file_frame, command=self.file_listbox.yview)
        scrollbar.pack(side="left", fill="y")
        self.file_listbox.config(yscrollcommand=scrollbar.set)

        add_file_btn = ctk.CTkButton(self.file_frame, text="Add Excel File(s)", command=self.add_files, fg_color="#0078FF")
        add_file_btn.pack(side="left", padx=10, pady=5)

        remove_file_btn = ctk.CTkButton(self.file_frame, text="Remove Selected", command=self.remove_selected, fg_color="#FF4500")
        remove_file_btn.pack(side="left", padx=5, pady=5)

        # Output Folder
        self.output_frame = ctk.CTkFrame(self)
        self.output_frame.pack(fill="x", padx=20, pady=5)
        self.output_folder_var = tk.StringVar()
        ctk.CTkLabel(self.output_frame, text="Output Folder:").pack(side="left", padx=(5,0))
        self.output_entry = ctk.CTkEntry(self.output_frame, textvariable=self.output_folder_var, width=400)
        self.output_entry.pack(side="left", padx=5)
        browse_output_btn = ctk.CTkButton(self.output_frame, text="Browse", command=self.browse_output, fg_color="#0078FF")
        browse_output_btn.pack(side="left", padx=5)

        # Options Frame
        self.options_frame = ctk.CTkFrame(self)
        self.options_frame.pack(fill="x", padx=20, pady=5)
        self.mode_var = tk.StringVar(value="by_column")
        ctk.CTkRadioButton(self.options_frame, text="Split by Column", variable=self.mode_var, value="by_column").pack(anchor="w", pady=2)
        ctk.CTkRadioButton(self.options_frame, text="Split by Header Values", variable=self.mode_var, value="by_value").pack(anchor="w", pady=2)
        ctk.CTkRadioButton(self.options_frame, text="Split by Sheet", variable=self.mode_var, value="by_sheet").pack(anchor="w", pady=2)

        self.csv_var = tk.BooleanVar(value=False)
        self.zip_var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(self.options_frame, text="Save as CSV (otherwise XLSX)", variable=self.csv_var).pack(anchor="w", pady=2)
        ctk.CTkCheckBox(self.options_frame, text="Zip all output files", variable=self.zip_var).pack(anchor="w", pady=2)

        # Start Button
        self.start_btn = ctk.CTkButton(self, text="Start Splitting", command=self.start_split, fg_color="#0078FF")
        self.start_btn.pack(pady=10)

        # Progress Bar
        self.progress = ctk.CTkProgressBar(self)
        self.progress.pack(fill="x", padx=20, pady=(0,10))
        self.progress.set(0)

        # Log Frame
        self.log_text = tk.Text(self, height=10)
        self.log_text.pack(fill="both", expand=True, padx=20, pady=(0,10))

        # -----------------------
        # Drag-and-drop using tkinterdnd2
       

    # -----------------------
    # GUI Methods
    # -----------------------
    def add_files(self):
        files = filedialog.askopenfilenames(title="Select Excel File(s)", filetypes=[("Excel Files","*.xlsx *.xls")])
        for f in files:
            if f not in self.files:
                self.files.append(f)
                self.file_listbox.insert(tk.END, os.path.basename(f))

    def remove_selected(self):
        selected = list(self.file_listbox.curselection())
        for index in reversed(selected):
            self.file_listbox.delete(index)
            del self.files[index]

    def browse_output(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.output_folder_var.set(folder)

    def drop_files(self, event):
        # Dragged files come as a string; split and add
        files = self.tk.splitlist(event.data)
        for f in files:
            if f not in self.files and (f.endswith(".xlsx") or f.endswith(".xls")):
                self.files.append(f)
                self.file_listbox.insert(tk.END, os.path.basename(f))

    def append_log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)

    def update_progress(self, completed, total):
        if total>0:
            self.progress.set(completed/total)
        else:
            self.progress.set(0)

    def start_split(self):
        if not self.files:
            messagebox.showerror("Error","Please add at least one Excel file.")
            return
        output_folder = self.output_folder_var.get().strip()
        mode = self.mode_var.get()
        save_as_csv = self.csv_var.get()
        zip_files = self.zip_var.get()

        # Disable button while running
        self.start_btn.configure(state="disabled")
        self.log_text.delete("1.0", tk.END)
        self.progress.set(0)

        # Run worker thread
        threading.Thread(target=split_worker, args=(
            self.files, output_folder, mode, save_as_csv, zip_files,
            self.append_log, self.update_progress, self.done_callback
        ), daemon=True).start()

    def done_callback(self, success, message):
        self.start_btn.configure(state="normal")
        self.append_log(message)
        if success:
            messagebox.showinfo("Done", message)
        else:
            messagebox.showerror("Error", message)


# -----------------------
# Run App
# -----------------------
if __name__ == "__main__":
    ctk.set_appearance_mode("Light")
    ctk.set_default_color_theme("blue")
    app = ExcelSplitterApp()
    app.mainloop()
