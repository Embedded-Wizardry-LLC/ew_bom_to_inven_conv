import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import csv
from datetime import datetime
from pathlib import Path
import os
import subprocess
import platform

def format_resistance(value_str):
    """Convert resistance value to proper format"""
    value_str = str(value_str).strip().replace(' ', '')

    if not value_str or value_str == '0':
        return '0Ω'

    if 'k' in value_str.lower():
        return value_str.replace('k', 'kΩ').replace('K', 'kΩ')
    if 'm' in value_str.lower() and 'ohm' not in value_str.lower():
        return value_str.replace('m', 'MΩ').replace('M', 'MΩ')

    if 'Ω' not in value_str:
        value_str += 'Ω'

    return value_str

def parse_csv(input_file, status_callback=None):
    """Parse the CSV and return inventory entries"""
    inventory_entries = []
    current_date = datetime.now().strftime('%m/%d/%Y')

    if status_callback:
        status_callback("Reading CSV file...")

    with open(input_file, 'r', encoding='utf-8') as f:
        reader = csv.reader(f, delimiter=';')
        rows = list(reader)

        if status_callback:
            status_callback(f"Found {len(rows)} rows, processing...")

        for idx, row in enumerate(rows):
            if len(row) < 16:
                continue

            if idx == 0 or 'description' in str(row[0]).lower():
                continue

            value = row[2]
            ewpn_1 = row[3].strip()
            ewpn_2 = row[4].strip()

            if not ewpn_1 and not ewpn_2:
                continue

            link_1 = row[5]
            link_2 = row[6]
            mfr_1 = row[7]
            mfr_2 = row[8]
            mpn_1 = row[10] if len(row) > 10 else ''
            mpn_2 = row[11] if len(row) > 11 else ''
            footprint = row[13] if len(row) > 13 else ''
            ppu_1 = row[14] if len(row) > 14 else '$0.10'
            ppu_2 = row[15] if len(row) > 15 else '$0.10'
            tolerance = row[18] if len(row) > 18 else '±1%'

            formatted_value = format_resistance(value)

            if ewpn_1:
                entry_1 = [ewpn_1, '0', 'N/A', 'Resistor', formatted_value,
                          tolerance, '', footprint, link_1, mfr_1, mpn_1,
                          ppu_1, '$0.00', '', 'N/A', current_date, '']
                inventory_entries.append(entry_1)

            if ewpn_2:
                entry_2 = [ewpn_2, '0', 'N/A', 'Resistor', formatted_value,
                          tolerance, '', footprint, link_2, mfr_2, mpn_2,
                          ppu_2, '$0.00', '', 'N/A', current_date, '']
                inventory_entries.append(entry_2)

    if status_callback:
        status_callback("Sorting entries...")

    inventory_entries.sort(key=lambda x: x[0])
    return inventory_entries

def open_file_location(filepath):
    """Open the folder containing the file"""
    if platform.system() == 'Windows':
        subprocess.run(['explorer', '/select,', filepath])
    elif platform.system() == 'Darwin':
        subprocess.run(['open', '-R', filepath])
    else:
        subprocess.run(['xdg-open', str(Path(filepath).parent)])

class ResistorInventoryConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Embedded Wizardry - Fusion to Inventory Spreadsheet Converter")

        # Compact sizing - everything visible without scrolling
        self.root.geometry("1300x750")

        # Center window
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        x = (screen_width - 1300) // 2
        y = (screen_height - 750) // 2
        self.root.geometry(f"1300x750+{x}+{y}")

        # Window properties
        self.root.lift()
        self.root.attributes('-topmost', True)
        self.root.after(100, lambda: self.root.attributes('-topmost', False))
        self.root.focus_force()

        # Professional color scheme
        self.bg_primary = '#f5f5f5'
        self.bg_secondary = '#ffffff'
        self.bg_accent = '#e8e8e8'
        self.text_primary = '#2c3e50'
        self.text_secondary = '#7f8c8d'
        self.accent_burgundy = '#8b2332'
        self.accent_dark = '#6b1a28'
        self.button_primary = '#34495e'
        self.button_hover = '#2c3e50'
        self.success_green = '#27ae60'
        self.info_blue = '#3498db'

        self.root.configure(bg=self.bg_primary)

        self.input_file = None
        self.output_file = None
        self.last_converted_file = None
        self.converted_entries = None

        self.create_ui()

    def create_ui(self):
        # Main container
        main = tk.Frame(self.root, bg=self.bg_primary)
        main.pack(fill=tk.BOTH, expand=True, padx=20, pady=15)

        # Header section - compact
        header = tk.Frame(main, bg=self.bg_primary)
        header.pack(fill=tk.X, pady=(0, 10))

        tk.Label(header, text="Embedded Wizardry",
                font=('Segoe UI', 20, 'bold'),
                bg=self.bg_primary, fg=self.text_primary).pack(anchor=tk.W)

        tk.Label(header, text="Fusion to Inventory Spreadsheet Converter",
                font=('Segoe UI', 12),
                bg=self.bg_primary, fg=self.text_secondary).pack(anchor=tk.W, pady=(2, 0))

        # Separator line
        tk.Frame(main, height=2, bg=self.accent_burgundy).pack(fill=tk.X, pady=(0, 10))

        # Content area - two columns
        content = tk.Frame(main, bg=self.bg_primary)
        content.pack(fill=tk.BOTH, expand=True)

        # Left column - Controls (narrower, fixed width)
        left = tk.Frame(content, bg=self.bg_primary, width=350)
        left.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        left.pack_propagate(False)  # Maintain fixed width

        # Step 1: Input file
        step1_frame = tk.LabelFrame(left, text=" Step 1: Input ",
                                   font=('Segoe UI', 10, 'bold'),
                                   bg=self.bg_secondary, fg=self.text_primary,
                                   padx=12, pady=10, relief=tk.FLAT,
                                   highlightbackground=self.bg_accent,
                                   highlightthickness=1)
        step1_frame.pack(fill=tk.X, pady=(0, 8))

        tk.Button(step1_frame, text="Browse for CSV File",
                 command=self.select_input,
                 font=('Segoe UI', 10),
                 bg=self.button_primary, fg='white',
                 activebackground=self.button_hover,
                 activeforeground='white',
                 padx=20, pady=10, relief=tk.FLAT, cursor='hand2',
                 borderwidth=0).pack(fill=tk.X, pady=(0, 8))

        self.input_label = tk.Label(step1_frame, text="No file selected",
                                    font=('Segoe UI', 9),
                                    bg=self.bg_accent, fg=self.text_secondary,
                                    anchor=tk.W, padx=10, pady=8)
        self.input_label.pack(fill=tk.X)

        # Step 2: Output options
        step2_frame = tk.LabelFrame(left, text=" Step 2: Save (Optional) ",
                                   font=('Segoe UI', 10, 'bold'),
                                   bg=self.bg_secondary, fg=self.text_primary,
                                   padx=12, pady=10, relief=tk.FLAT,
                                   highlightbackground=self.bg_accent,
                                   highlightthickness=1)
        step2_frame.pack(fill=tk.X, pady=(0, 8))

        tk.Button(step2_frame, text="Save to File",
                 command=self.select_output,
                 font=('Segoe UI', 10),
                 bg=self.button_primary, fg='white',
                 activebackground=self.button_hover,
                 activeforeground='white',
                 padx=20, pady=10, relief=tk.FLAT, cursor='hand2',
                 borderwidth=0).pack(fill=tk.X, pady=(0, 8))

        self.output_label = tk.Label(step2_frame, text="Not saving to file",
                                     font=('Segoe UI', 9),
                                     bg=self.bg_accent, fg=self.text_secondary,
                                     anchor=tk.W, padx=10, pady=8)
        self.output_label.pack(fill=tk.X)

        # Step 3: Convert button
        step3_frame = tk.LabelFrame(left, text=" Step 3: Convert ",
                                   font=('Segoe UI', 10, 'bold'),
                                   bg=self.bg_secondary, fg=self.text_primary,
                                   padx=12, pady=10, relief=tk.FLAT,
                                   highlightbackground=self.bg_accent,
                                   highlightthickness=1)
        step3_frame.pack(fill=tk.X, pady=(0, 8))

        self.convert_btn = tk.Button(step3_frame, text="Start Conversion",
                                     command=self.convert,
                                     font=('Segoe UI', 11, 'bold'),
                                     bg=self.accent_burgundy, fg='white',
                                     activebackground=self.accent_dark,
                                     activeforeground='white',
                                     padx=25, pady=15, relief=tk.FLAT,
                                     cursor='hand2', borderwidth=0)
        self.convert_btn.pack(fill=tk.X)

        # Copy to clipboard button
        copy_frame = tk.LabelFrame(left, text=" Step 4: Copy ",
                                  font=('Segoe UI', 10, 'bold'),
                                  bg=self.bg_secondary, fg=self.text_primary,
                                  padx=12, pady=10, relief=tk.FLAT,
                                  highlightbackground=self.bg_accent,
                                  highlightthickness=1)
        copy_frame.pack(fill=tk.X, pady=(0, 8))

        self.copy_btn = tk.Button(copy_frame, text="Copy to Clipboard",
                                 command=self.copy_to_clipboard,
                                 font=('Segoe UI', 10, 'bold'),
                                 bg=self.success_green, fg='white',
                                 activebackground='#229954',
                                 activeforeground='white',
                                 padx=20, pady=12, relief=tk.FLAT,
                                 cursor='hand2', state=tk.DISABLED,
                                 borderwidth=0)
        self.copy_btn.pack(fill=tk.X)

        # Open folder button
        folder_frame = tk.LabelFrame(left, text=" Find File ",
                                    font=('Segoe UI', 10, 'bold'),
                                    bg=self.bg_secondary, fg=self.text_primary,
                                    padx=12, pady=10, relief=tk.FLAT,
                                    highlightbackground=self.bg_accent,
                                    highlightthickness=1)
        folder_frame.pack(fill=tk.X)

        self.find_btn = tk.Button(folder_frame, text="Open Folder",
                                 command=self.open_folder,
                                 font=('Segoe UI', 10),
                                 bg=self.info_blue, fg='#000000',
                                 activebackground='#2980b9',
                                 activeforeground='#000000',
                                 padx=20, pady=10, relief=tk.FLAT,
                                 cursor='hand2', state=tk.DISABLED,
                                 borderwidth=0)
        self.find_btn.pack(fill=tk.X)

        # Right column - Output preview and status
        right = tk.Frame(content, bg=self.bg_primary)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Output preview section
        preview_frame = tk.LabelFrame(right, text=" TSV Output Preview ",
                                     font=('Segoe UI', 10, 'bold'),
                                     bg=self.bg_secondary, fg=self.text_primary,
                                     padx=10, pady=10, relief=tk.FLAT,
                                     highlightbackground=self.bg_accent,
                                     highlightthickness=1)
        preview_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        # Preview text area
        preview_container = tk.Frame(preview_frame, bg=self.bg_secondary)
        preview_container.pack(fill=tk.BOTH, expand=True)

        self.preview_text = tk.Text(preview_container,
                                    bg='#fafafa', fg=self.text_primary,
                                    font=('Consolas', 8),
                                    relief=tk.FLAT, padx=8, pady=8,
                                    wrap=tk.NONE,
                                    borderwidth=1,
                                    highlightbackground=self.bg_accent,
                                    highlightthickness=1)

        preview_scroll_y = tk.Scrollbar(preview_container, command=self.preview_text.yview)
        preview_scroll_x = tk.Scrollbar(preview_container, command=self.preview_text.xview, orient=tk.HORIZONTAL)
        self.preview_text.config(yscrollcommand=preview_scroll_y.set, xscrollcommand=preview_scroll_x.set)

        preview_scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        preview_scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.preview_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Status log section
        status_frame = tk.LabelFrame(right, text=" Status Log ",
                                    font=('Segoe UI', 10, 'bold'),
                                    bg=self.bg_secondary, fg=self.text_primary,
                                    padx=10, pady=10, relief=tk.FLAT,
                                    highlightbackground=self.bg_accent,
                                    highlightthickness=1)
        status_frame.pack(fill=tk.X)

        text_container = tk.Frame(status_frame, bg=self.bg_secondary)
        text_container.pack(fill=tk.BOTH, expand=True)

        self.status_text = tk.Text(text_container,
                                   bg='#fafafa', fg=self.text_primary,
                                   font=('Consolas', 8),
                                   relief=tk.FLAT, padx=8, pady=8,
                                   wrap=tk.WORD, cursor='arrow',
                                   height=6,
                                   borderwidth=1,
                                   highlightbackground=self.bg_accent,
                                   highlightthickness=1)

        status_scrollbar = tk.Scrollbar(text_container, command=self.status_text.yview)
        self.status_text.config(yscrollcommand=status_scrollbar.set)

        status_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.status_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Initial status message
        self.log("System ready. Select CSV file to begin.")

    def select_input(self):
        file = filedialog.askopenfilename(
            title="Select Input CSV File",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if file:
            self.input_file = file
            name = Path(file).name
            if len(name) > 30:
                name = name[:27] + "..."
            self.input_label.config(text=name, fg=self.success_green)
            self.log(f"Input: {Path(file).name}")

    def select_output(self):
        if self.input_file:
            default = f"{Path(self.input_file).stem}_inventory.tsv"
            init_dir = Path(self.input_file).parent
        else:
            default = "inventory_output.tsv"
            init_dir = None

        file = filedialog.asksaveasfilename(
            title="Choose Save Location",
            defaultextension=".tsv",
            initialfile=default,
            initialdir=init_dir,
            filetypes=[("TSV files", "*.tsv"), ("Text files", "*.txt"), ("All files", "*.*")]
        )
        if file:
            self.output_file = file
            name = Path(file).name
            if len(name) > 30:
                name = name[:27] + "..."
            self.output_label.config(text=name, fg=self.success_green)
            self.log(f"Save: {Path(file).name}")

    def copy_to_clipboard(self):
        """Copy TSV data to clipboard"""
        if self.converted_entries:
            try:
                tsv_string = ""
                for entry in self.converted_entries:
                    tsv_string += "\t".join(str(field) for field in entry) + "\n"

                self.root.clipboard_clear()
                self.root.clipboard_append(tsv_string)
                self.root.update()

                self.log(f"Copied {len(self.converted_entries)} rows!")
                messagebox.showinfo("Copied!",
                                  f"Copied {len(self.converted_entries)} rows.\n\nPaste into your spreadsheet!")
            except Exception as e:
                self.log(f"Copy error: {e}")
                messagebox.showerror("Copy Error", f"Failed:\n{e}")

    def open_folder(self):
        if self.last_converted_file and Path(self.last_converted_file).exists():
            try:
                open_file_location(self.last_converted_file)
                self.log("Folder opened")
            except Exception as e:
                messagebox.showinfo("Location", f"File:\n{self.last_converted_file}")

    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.status_text.see(tk.END)
        self.root.update()

    def convert(self):
        if not self.input_file:
            messagebox.showwarning("No Input", "Select a CSV file first.")
            self.log("Error: No file selected")
            return

        self.convert_btn.config(state=tk.DISABLED, text="Converting...")

        try:
            self.log("Converting...")

            entries = parse_csv(self.input_file, self.log)
            self.converted_entries = entries

            self.log(f"Parsed {len(entries)} entries")

            # Display in preview
            self.preview_text.delete(1.0, tk.END)
            for entry in entries:
                tsv_line = "\t".join(str(field) for field in entry)
                self.preview_text.insert(tk.END, tsv_line + "\n")

            self.copy_btn.config(state=tk.NORMAL)

            # Save if requested
            if self.output_file:
                with open(self.output_file, 'w', encoding='utf-8', newline='') as f:
                    writer = csv.writer(f, delimiter='\t')
                    writer.writerows(entries)

                self.last_converted_file = self.output_file
                self.find_btn.config(state=tk.NORMAL)
                self.log(f"Saved: {Path(self.output_file).name}")

            self.log("Done! Ready to copy.")

            messagebox.showinfo("Complete!",
                              f"Converted {len(entries)} entries.\n\n"
                              f"✓ Preview ready\n"
                              f"✓ Click 'Copy to Clipboard' to paste!")

        except Exception as e:
            self.log(f"Error: {str(e)}")
            messagebox.showerror("Error", f"Conversion failed:\n{e}")

        finally:
            self.convert_btn.config(state=tk.NORMAL, text="Start Conversion")

def main():
    root = tk.Tk()
    root.withdraw()
    app = ResistorInventoryConverter(root)
    root.deiconify()
    root.lift()
    root.focus_force()
    root.attributes('-topmost', True)
    root.after(200, lambda: root.attributes('-topmost', False))
    root.mainloop()

if __name__ == "__main__":
    main()