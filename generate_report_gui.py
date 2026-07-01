import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import datetime

# Determine base directory (handles running as script or compiled bundle)
if getattr(sys, 'frozen', False):
    base_dir = os.path.dirname(sys.executable)
else:
    base_dir = os.path.dirname(__file__)

# Import generate_attendance_report function from src.generate_report
# Add src folder to python path to allow clean imports
sys.path.append(os.path.join(base_dir, 'src'))
try:
    from generate_report import generate_attendance_report
except ImportError:
    # Fallback if imported from src directory
    try:
        from src.generate_report import generate_attendance_report
    except ImportError:
        def generate_attendance_report(*args, **kwargs):
            raise ImportError("Could not locate generate_report.py in the src directory.")

class AttendanceApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Attendance Report Generator")
        self.root.geometry("620x450")
        self.root.resizable(False, False)
        
        # Set theme colors
        self.bg_color = "#f5f6f8"
        self.primary_color = "#4a69bd"
        
        self.root.configure(bg=self.bg_color)
        
        self.style = ttk.Style()
        self.style.theme_use('clam')
        
        # Custom styles
        self.style.configure("TFrame", background=self.bg_color)
        self.style.configure("TLabel", background=self.bg_color, font=("Segoe UI", 10))
        self.style.configure("Header.TLabel", font=("Segoe UI", 12, "bold"))
        self.style.configure("Status.TLabel", font=("Segoe UI", 10, "italic"))
        self.style.configure("TButton", font=("Segoe UI", 10))
        self.style.configure("Primary.TButton", background=self.primary_color, foreground="white", font=("Segoe UI", 10, "bold"))
        self.style.map("Primary.TButton", background=[("active", "#3b539a")])
        
        # State variables
        self.csv_path = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.template_path = os.path.join(base_dir, "templates", "Attendance_Report_LNJ_Corporate.xlsx")
        
        self.build_ui()
        
    def build_ui(self):
        # Main container with padding
        main_frame = ttk.Frame(self.root, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Title Label
        title = ttk.Label(main_frame, text="LNJ Corporate Attendance Report Generator", style="Header.TLabel")
        title.pack(anchor=tk.W, pady=(0, 15))
        
        # File selector frame
        file_frame = ttk.Frame(main_frame)
        file_frame.pack(fill=tk.X, pady=5)
        
        csv_label = ttk.Label(file_frame, text="Select Raw CSV File:")
        csv_label.pack(anchor=tk.W)
        
        csv_entry_frame = ttk.Frame(file_frame)
        csv_entry_frame.pack(fill=tk.X, pady=(2, 5))
        
        csv_entry = ttk.Entry(csv_entry_frame, textvariable=self.csv_path, font=("Segoe UI", 9))
        csv_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        browse_btn = ttk.Button(csv_entry_frame, text="Browse...", command=self.browse_csv)
        browse_btn.pack(side=tk.RIGHT)
        
        # Progress & Log Text Frame
        log_frame = ttk.Frame(main_frame)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        log_label = ttk.Label(log_frame, text="Execution Log:")
        log_label.pack(anchor=tk.W)
        
        self.log_txt = tk.Text(log_frame, height=10, font=("Consolas", 9), wrap=tk.WORD, borderwidth=1, relief="solid")
        self.log_txt.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # Status Message
        self.status_var = tk.StringVar(value="Status: Ready")
        self.status_label = ttk.Label(main_frame, textvariable=self.status_var, style="Status.TLabel")
        self.status_label.pack(anchor=tk.W, pady=5)
        
        # Output Location label
        self.loc_label = ttk.Label(main_frame, text="", font=("Segoe UI", 9, "bold"), foreground="#2ed573")
        self.loc_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Control Buttons Frame
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        
        self.generate_btn = ttk.Button(btn_frame, text="Generate Report", style="Primary.TButton", command=self.start_generation_thread)
        self.generate_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        self.open_file_btn = ttk.Button(btn_frame, text="Open Generated File", state=tk.DISABLED, command=self.open_generated_file)
        self.open_file_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        self.open_folder_btn = ttk.Button(btn_frame, text="Open Folder", state=tk.DISABLED, command=self.open_output_folder)
        self.open_folder_btn.pack(side=tk.LEFT)
        
    def browse_csv(self):
        filetypes = (("CSV Files", "*.csv"), ("All Files", "*.*"))
        path = filedialog.askopenfilename(title="Select Raw Attendance CSV", filetypes=filetypes)
        if path:
            self.csv_path.set(os.path.normpath(path))
            self.status_var.set("Status: CSV selected.")
            
    def append_log(self, text):
        self.log_txt.insert(tk.END, text + "\n")
        self.log_txt.see(tk.END)
        
    def update_status(self, status):
        self.status_var.set(f"Status: {status}")
        self.root.update_idletasks()
        
    def start_generation_thread(self):
        csv_file = self.csv_path.get()
        if not csv_file:
            messagebox.showwarning("Warning", "Please select a raw CSV file first.")
            return
            
        if not os.path.exists(csv_file):
            messagebox.showerror("Error", f"Selected CSV file does not exist:\n{csv_file}")
            return
            
        if not os.path.exists(self.template_path):
            messagebox.showerror("Error", f"Reference template file not found at:\n{self.template_path}")
            return
            
        # Disable buttons during execution
        self.generate_btn.config(state=tk.DISABLED)
        self.open_file_btn.config(state=tk.DISABLED)
        self.open_folder_btn.config(state=tk.DISABLED)
        
        # Clear logs
        self.log_txt.delete('1.0', tk.END)
        self.loc_label.config(text="")
        
        # Start execution thread
        t = threading.Thread(target=self.run_generation, args=(csv_file,))
        t.daemon = True
        t.start()
        
    def run_generation(self, csv_file):
        try:
            self.update_status("Processing report in background...")
            self.append_log("Starting report generation...")
            
            # Setup output file name
            csv_name = os.path.splitext(os.path.basename(csv_file))[0]
            outputs_dir = os.path.join(base_dir, "outputs")
            if not os.path.exists(outputs_dir):
                os.makedirs(outputs_dir)
                
            out_file = os.path.join(outputs_dir, f"Attendance_Report_LNJ_Corporate_{csv_name}.xlsx")
            self.output_path_var.set(os.path.normpath(out_file))
            
            # Run calculations and write report
            # Pass a callback function to get logs
            generate_attendance_report(
                csv_path=csv_file,
                template_path=self.template_path,
                output_path=out_file,
                status_callback=lambda msg: self.root.after(0, self.append_log, msg)
            )
            
            # Successful completion
            self.root.after(0, self.on_generation_success)
        except Exception as e:
            self.root.after(0, self.on_generation_error, str(e))
            
    def on_generation_success(self):
        self.update_status("Report generated successfully!")
        self.loc_label.config(text=f"Location: {self.output_path_var.get()}")
        self.generate_btn.config(state=tk.NORMAL)
        self.open_file_btn.config(state=tk.NORMAL)
        self.open_folder_btn.config(state=tk.NORMAL)
        
        # Ask if they want to open the file immediately
        if messagebox.askyesno("Success", "Attendance report generated successfully!\nWould you like to open the generated Excel file now?"):
            self.open_generated_file()
            
    def on_generation_error(self, err_msg):
        self.update_status("Failed to generate report.")
        self.append_log(f"\n[ERROR] Generation failed:\n{err_msg}")
        self.generate_btn.config(state=tk.NORMAL)
        messagebox.showerror("Error", f"Failed to generate report:\n{err_msg}")
        
    def open_generated_file(self):
        path = self.output_path_var.get()
        if path and os.path.exists(path):
            try:
                os.startfile(path)
            except Exception as e:
                messagebox.showerror("Error", f"Could not open file:\n{str(e)}")
        else:
            messagebox.showerror("Error", "File does not exist.")
            
    def open_output_folder(self):
        path = self.output_path_var.get()
        if path:
            folder = os.path.dirname(path)
            if os.path.exists(folder):
                try:
                    os.startfile(folder)
                except Exception as e:
                    messagebox.showerror("Error", f"Could not open folder:\n{str(e)}")

def main():
    root = tk.Tk()
    app = AttendanceApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
