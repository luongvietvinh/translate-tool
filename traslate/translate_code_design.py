import os
import time
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinterdnd2 import TkinterDnD, DND_FILES
from openpyxl import load_workbook
from ttkbootstrap import Style, ttk
from translator import Translator
from Tescase_dictionary import testCase_dict

translator = Translator(testCase_dict)

class ExcelTranslateApp:
    MAX_FILES = 10

    def __init__(self, root):
        self.root = root
        self.root.title("✨ Excel Translator ✨")
        self.root.geometry("750x400")
        self.root.resizable(True, True)

        self.file_paths = []
        self.selected_sheet = tk.StringVar()
        self.progress_var = tk.DoubleVar()

        self.setup_widgets()

    def setup_widgets(self):
        frame = ttk.Frame(self.root, padding=10)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="📁 Kéo thả hoặc chọn tối đa 10 file Excel",
                  font=("Segoe UI", 12)).pack(pady=8)

        self.drop_frame = tk.Frame(frame, height=100, width=700, bg="#e0f7fa", relief=tk.RIDGE, bd=2)
        self.drop_frame.pack(pady=5)
        self.drop_frame.pack_propagate(False)

        self.drop_label = ttk.Label(self.drop_frame, text="(Kéo thả file .xlsx vào đây)", font=("Segoe UI", 11))
        self.drop_label.pack(expand=True)

        self.drop_frame.drop_target_register(DND_FILES)
        self.drop_frame.dnd_bind('<<Drop>>', self.on_drop_files)

        ttk.Button(frame, text="📂 Chọn file", bootstyle="primary", command=self.browse_files).pack(pady=5)

        self.sheet_dropdown = ttk.Combobox(frame, textvariable=self.selected_sheet,
                                           state='readonly', width=60, bootstyle="info")
        self.sheet_dropdown.pack(pady=10)

        ttk.Button(frame, text="🌍 Dịch và Lưu File", bootstyle="success", command=self.start_translation).pack(pady=5)
        ttk.Button(frame, text="❌ Xóa tất cả file", bootstyle="danger", command=self.reset_drop_frame).pack(pady=5)

        # Text log
        self.log_text = tk.Text(frame, height=8, state='disabled')
        self.log_text.pack(fill=tk.BOTH, pady=(10,0))

        # Progress bar
        self.progress_bar = ttk.Progressbar(frame, length=700, mode='determinate', variable=self.progress_var)
        self.progress_bar.pack(pady=5)

    def log(self, message):
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')

    def browse_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel Files", "*.xlsx")])
        self.add_files(files)

    def on_drop_files(self, event):
        raw_files = self.root.tk.splitlist(event.data)
        self.add_files(raw_files)

    def add_files(self, files):
        valid_files = [f for f in files if f.endswith(".xlsx")]
        if not valid_files:
            messagebox.showerror("Lỗi", "Không tìm thấy file .xlsx hợp lệ.")
            return

        for f in valid_files:
            if f not in self.file_paths and len(self.file_paths) < self.MAX_FILES:
                self.file_paths.append(f)

        self.update_drop_frame()
        if self.file_paths:
            try:
                wb = load_workbook(filename=self.file_paths[0], read_only=True)
                sheet_names = wb.sheetnames
                self.sheet_dropdown['values'] = ['Tất cả'] + sheet_names
                self.selected_sheet.set('Tất cả')
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể đọc sheet từ file.\n{e}")

    def update_drop_frame(self):
        for widget in self.drop_frame.winfo_children():
            widget.destroy()
        if self.file_paths:
            files_display = "\n".join([os.path.basename(f) for f in self.file_paths])
            ttk.Label(self.drop_frame, text=f"✅ {len(self.file_paths)} file đã chọn:\n{files_display}",
                      font=("Segoe UI", 10), justify="center").pack(expand=True)
            self.drop_frame.config(bg="#c8e6c9")
        else:
            self.reset_drop_frame()

    def reset_drop_frame(self):
        self.file_paths.clear()
        self.sheet_dropdown['values'] = []
        self.selected_sheet.set("")
        for widget in self.drop_frame.winfo_children():
            widget.destroy()
        self.drop_label = ttk.Label(self.drop_frame, text="(Kéo thả file .xlsx vào đây)", font=("Segoe UI", 11))
        self.drop_label.pack(expand=True)
        self.drop_frame.config(bg="#e0f7fa")
        self.progress_var.set(0)
        self.log_text.config(state='normal')
        self.log_text.delete("1.0", tk.END)
        self.log_text.config(state='disabled')

    def get_unique_filename(self, directory, base_name, extension):
        filename = f"{base_name}{extension}"
        counter = 1
        while os.path.exists(os.path.join(directory, filename)):
            filename = f"{base_name}_{counter}{extension}"
            counter += 1
        return os.path.join(directory, filename)

    def start_translation(self):
        if not self.file_paths:
            messagebox.showerror("Thiếu thông tin", "Vui lòng chọn ít nhất một file Excel.")
            return
        # Start translation in a separate thread to keep GUI responsive
        threading.Thread(target=self.translate_files, daemon=True).start()

    def translate_files(self):
        start_time = time.time()
        total_files = len(self.file_paths)
        self.progress_var.set(0)

        for i, path in enumerate(self.file_paths, 1):
            self.log(f"📄 Đang xử lý file: {os.path.basename(path)}")
            try:
                wb = load_workbook(filename=path)
                sheets_to_translate = wb.sheetnames if self.selected_sheet.get() == "Tất cả" else [self.selected_sheet.get()]

                for idx, sheet_name in enumerate(sheets_to_translate, 1):
                    self.log(f"   📝 Sheet: {sheet_name} ({idx}/{len(sheets_to_translate)})")
                    ws = wb[sheet_name]

                    for row in ws.iter_rows():
                        for cell in row:
                            if isinstance(cell.value, str) and cell.value.strip():
                                original_text = cell.value.strip()
                                translated = testCase_dict.get(original_text, original_text)
                                if translated != original_text:
                                    cell.value = translated

                base_dir = os.path.dirname(path)
                base_name = os.path.splitext(os.path.basename(path))[0] + "_translated"
                save_path = self.get_unique_filename(base_dir, base_name, ".xlsx")
                wb.save(save_path)
                self.log(f"✅ Lưu thành công: {os.path.basename(save_path)}")
            except Exception as e:
                self.log(f"❌ Lỗi file {os.path.basename(path)}: {e}")

            self.progress_var.set(i / total_files * 100)

        elapsed = time.time() - start_time
        minutes = int(elapsed // 60)
        seconds = elapsed % 60
        self.log(f"🕒 Dịch hoàn tất trong {minutes:02d}:{seconds:05.2f}")
        messagebox.showinfo("✅ Hoàn tất", f"Đã xử lý {total_files} file thành công.")

if __name__ == "__main__":
    app_root = TkinterDnD.Tk()
    style = Style("flatly")
    ExcelTranslateApp(app_root)
    app_root.mainloop()
