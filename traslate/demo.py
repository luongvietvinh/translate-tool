import os
import time
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinterdnd2 import TkinterDnD, DND_FILES
from openpyxl import load_workbook
from ttkbootstrap import Style, ttk
import json
import re
import pyperclip
from Tescase_dictionary import testCase_dict

# Giả định Translator chỉ sử dụng testCase_dict
class Translator:
    def __init__(self, dictionary):
        self.dictionary = dictionary

    def translate(self, text):
        return self.dictionary.get(text, text)

translator = Translator(testCase_dict)

class ExcelTranslateApp:
    MAX_FILES = 10

    def __init__(self, root):
        self.root = root
        self.root.title("✨ Excel Translator & Text Extractor ✨")
        self.root.geometry("750x550")
        self.root.resizable(True, True)

        self.translate_file_paths = []
        self.extract_file_paths = []
        self.translate_sheet = tk.StringVar()
        self.extract_sheet = tk.StringVar()
        self.translate_progress_var = tk.DoubleVar()
        self.extract_progress_var = tk.DoubleVar()

        self.setup_widgets()

    def setup_widgets(self):
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Tab 1: Dịch file
        translate_frame = ttk.Frame(notebook, padding=10)
        notebook.add(translate_frame, text="Dịch File Excel")

        # Tab 2: Trích xuất text
        extract_frame = ttk.Frame(notebook, padding=10)
        notebook.add(extract_frame, text="Trích Xuất Text")

        # --- Tab 1: Giao diện dịch file ---
        ttk.Label(translate_frame, text="📁 Kéo thả hoặc chọn tối đa 10 file Excel để dịch",
                  font=("Segoe UI", 12)).pack(pady=8)

        self.translate_drop_frame = tk.Frame(translate_frame, height=100, width=700, bg="#e0f7fa", relief=tk.RIDGE, bd=2)
        self.translate_drop_frame.pack(pady=5)
        self.translate_drop_frame.pack_propagate(False)

        self.translate_drop_label = ttk.Label(self.translate_drop_frame, text="(Kéo thả file .xlsx vào đây)", font=("Segoe UI", 11))
        self.translate_drop_label.pack(expand=True)

        self.translate_drop_frame.drop_target_register(DND_FILES)
        self.translate_drop_frame.dnd_bind('<<Drop>>', self.on_drop_translate_files)

        ttk.Button(translate_frame, text="📂 Chọn file", bootstyle="primary", command=self.browse_translate_files).pack(pady=5)

        self.translate_sheet_dropdown = ttk.Combobox(translate_frame, textvariable=self.translate_sheet,
                                                    state='readonly', width=60, bootstyle="info")
        self.translate_sheet_dropdown.pack(pady=10)

        ttk.Button(translate_frame, text="🌍 Dịch và Lưu File", bootstyle="success", command=self.start_translation).pack(pady=5)
        ttk.Button(translate_frame, text="❌ Xóa tất cả file", bootstyle="danger", command=self.reset_translate_drop_frame).pack(pady=5)

        self.translate_log_text = tk.Text(translate_frame, height=8, state='disabled')
        self.translate_log_text.pack(fill=tk.BOTH, pady=(10, 0))

        self.translate_progress_bar = ttk.Progressbar(translate_frame, length=700, mode='determinate', variable=self.translate_progress_var)
        self.translate_progress_bar.pack(pady=5)

        # --- Tab 2: Giao diện trích xuất text ---
        ttk.Label(extract_frame, text="📁 Kéo thả hoặc chọn file Excel để trích xuất text",
                  font=("Segoe UI", 12)).pack(pady=8)

        self.extract_drop_frame = tk.Frame(extract_frame, height=100, width=700, bg="#e0f7fa", relief=tk.RIDGE, bd=2)
        self.extract_drop_frame.pack(pady=5)
        self.extract_drop_frame.pack_propagate(False)

        self.extract_drop_label = ttk.Label(self.extract_drop_frame, text="(Kéo thả file .xlsx vào đây)", font=("Segoe UI", 11))
        self.extract_drop_label.pack(expand=True)

        self.extract_drop_frame.drop_target_register(DND_FILES)
        self.extract_drop_frame.dnd_bind('<<Drop>>', self.on_drop_extract_files)

        ttk.Button(extract_frame, text="📂 Chọn file", bootstyle="primary", command=self.browse_extract_files).pack(pady=5)

        self.extract_sheet_dropdown = ttk.Combobox(extract_frame, textvariable=self.extract_sheet,
                                                  state='readonly', width=60, bootstyle="info")
        self.extract_sheet_dropdown.pack(pady=10)

        ttk.Button(extract_frame, text="📜 Trích Xuất Text", bootstyle="info", command=self.start_extract_text).pack(pady=5)
        ttk.Button(extract_frame, text="❌ Xóa tất cả file", bootstyle="danger", command=self.reset_extract_drop_frame).pack(pady=5)

        # Frame chứa nhãn và nút Copy All
        log_header_frame = ttk.Frame(extract_frame)
        log_header_frame.pack(fill=tk.X, pady=(5, 0))
        ttk.Label(log_header_frame, text="📜 Danh sách text trích xuất:", font=("Segoe UI", 10)).pack(side=tk.LEFT)
        ttk.Button(log_header_frame, text="📋 Copy All", bootstyle="secondary", command=self.copy_all_text).pack(side=tk.RIGHT)

        # Console chính: hiển thị danh sách text trích xuất với scrollbar
        extract_log_frame = ttk.Frame(extract_frame)
        extract_log_frame.pack(fill=tk.BOTH, pady=(0, 5))
        self.extract_log_text = tk.Text(extract_log_frame, height=6, state='disabled')
        self.extract_log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar = ttk.Scrollbar(extract_log_frame, orient=tk.VERTICAL, command=self.extract_log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.extract_log_text.config(yscrollcommand=scrollbar.set)

        # Console phụ: hiển thị thông báo tiến trình và lỗi
        ttk.Label(extract_frame, text="📋 Log tiến trình:", font=("Segoe UI", 10)).pack(anchor="w", pady=(5, 0))
        self.extract_status_log = tk.Text(extract_frame, height=4, state='disabled')
        self.extract_status_log.pack(fill=tk.BOTH, pady=(0, 5))

        self.extract_progress_bar = ttk.Progressbar(extract_frame, length=700, mode='determinate', variable=self.extract_progress_var)
        self.extract_progress_bar.pack(pady=5)

    def log(self, text_widget, message):
        text_widget.config(state='normal')
        text_widget.insert(tk.END, f"{message}\n")
        text_widget.see(tk.END)
        text_widget.config(state='disabled')

    def copy_all_text(self):
        """Sao chép toàn bộ nội dung trong extract_log_text vào clipboard."""
        self.extract_log_text.config(state='normal')
        text = self.extract_log_text.get("1.0", tk.END).strip()
        self.extract_log_text.config(state='disabled')
        if text:
            pyperclip.copy(text)
            messagebox.showinfo("Thành công", "Đã sao chép toàn bộ text trích xuất vào clipboard!")
        else:
            messagebox.showwarning("Cảnh báo", "Không có text để sao chép!")

    def browse_translate_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel Files", "*.xlsx")])
        self.add_translate_files(files)

    def browse_extract_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel Files", "*.xlsx")])
        self.add_extract_files(files)

    def on_drop_translate_files(self, event):
        raw_files = self.root.tk.splitlist(event.data)
        self.add_translate_files(raw_files)

    def on_drop_extract_files(self, event):
        raw_files = self.root.tk.splitlist(event.data)
        self.add_extract_files(raw_files)

    def add_translate_files(self, files):
        valid_files = [f for f in files if f.endswith(".xlsx")]
        if not valid_files:
            messagebox.showerror("Lỗi", "Không tìm thấy file .xlsx hợp lệ.")
            return

        for f in valid_files:
            if f not in self.translate_file_paths and len(self.translate_file_paths) < self.MAX_FILES:
                self.translate_file_paths.append(f)

        self.update_translate_drop_frame()
        if self.translate_file_paths:
            try:
                wb = load_workbook(filename=self.translate_file_paths[0], read_only=True)
                sheet_names = wb.sheetnames
                self.translate_sheet_dropdown['values'] = ['Tất cả'] + sheet_names
                self.translate_sheet.set('Tất cả')
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể đọc sheet từ file.\n{e}")

    def add_extract_files(self, files):
        valid_files = [f for f in files if f.endswith(".xlsx")]
        if not valid_files:
            messagebox.showerror("Lỗi", "Không tìm thấy file .xlsx hợp lệ.")
            return

        for f in valid_files:
            if f not in self.extract_file_paths and len(self.extract_file_paths) < self.MAX_FILES:
                self.extract_file_paths.append(f)

        self.update_extract_drop_frame()
        if self.extract_file_paths:
            try:
                wb = load_workbook(filename=self.extract_file_paths[0], read_only=True)
                sheet_names = wb.sheetnames
                self.extract_sheet_dropdown['values'] = ['Tất cả'] + sheet_names
                self.extract_sheet.set('Tất cả')
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể đọc sheet từ file.\n{e}")

    def update_translate_drop_frame(self):
        for widget in self.translate_drop_frame.winfo_children():
            widget.destroy()
        if self.translate_file_paths:
            files_display = "\n".join([os.path.basename(f) for f in self.translate_file_paths])
            ttk.Label(self.translate_drop_frame, text=f"✅ {len(self.translate_file_paths)} file đã chọn:\n{files_display}",
                      font=("Segoe UI", 10), justify="center").pack(expand=True)
            self.translate_drop_frame.config(bg="#c8e6c9")
        else:
            self.reset_translate_drop_frame()

    def update_extract_drop_frame(self):
        for widget in self.extract_drop_frame.winfo_children():
            widget.destroy()
        if self.extract_file_paths:
            files_display = "\n".join([os.path.basename(f) for f in self.extract_file_paths])
            ttk.Label(self.extract_drop_frame, text=f"✅ {len(self.extract_file_paths)} file đã chọn:\n{files_display}",
                      font=("Segoe UI", 10), justify="center").pack(expand=True)
            self.extract_drop_frame.config(bg="#c8e6c9")
        else:
            self.reset_extract_drop_frame()

    def reset_translate_drop_frame(self):
        self.translate_file_paths.clear()
        self.translate_sheet_dropdown['values'] = []
        self.translate_sheet.set("")
        for widget in self.translate_drop_frame.winfo_children():
            widget.destroy()
        self.translate_drop_label = ttk.Label(self.translate_drop_frame, text="(Kéo thả file .xlsx vào đây)", font=("Segoe UI", 11))
        self.translate_drop_label.pack(expand=True)
        self.translate_drop_frame.config(bg="#e0f7fa")
        self.translate_progress_var.set(0)
        self.translate_log_text.config(state='normal')
        self.translate_log_text.delete("1.0", tk.END)
        self.translate_log_text.config(state='disabled')

    def reset_extract_drop_frame(self):
        self.extract_file_paths.clear()
        self.extract_sheet_dropdown['values'] = []
        self.extract_sheet.set("")
        for widget in self.extract_drop_frame.winfo_children():
            widget.destroy()
        self.extract_drop_label = ttk.Label(self.extract_drop_frame, text="(Kéo thả file .xlsx vào đây)", font=("Segoe UI", 11))
        self.extract_drop_label.pack(expand=True)
        self.extract_drop_frame.config(bg="#e0f7fa")
        self.extract_progress_var.set(0)
        self.extract_log_text.config(state='normal')
        self.extract_log_text.delete("1.0", tk.END)
        self.extract_log_text.config(state='disabled')
        self.extract_status_log.config(state='normal')
        self.extract_status_log.delete("1.0", tk.END)
        self.extract_status_log.config(state='disabled')

    def get_unique_filename(self, directory, base_name, extension):
        filename = f"{base_name}{extension}"
        counter = 1
        while os.path.exists(os.path.join(directory, filename)):
            filename = f"{base_name}_{counter}{extension}"
            counter += 1
        return os.path.join(directory, filename)

    def is_valid_text(self, text):
        # Bỏ qua chuỗi rỗng, không phải string, hoặc chỉ chứa khoảng trắng
        if not text or not isinstance(text, str) or not text.strip():
            return False
        # Loại bỏ công thức Excel (bắt đầu bằng '=')
        if text.strip().startswith('='):
            return False
        return True

    def start_extract_text(self):
        if not self.extract_file_paths:
            messagebox.showerror("Thiếu thông tin", "Vui lòng chọn ít nhất một file Excel để trích xuất.")
            return
        threading.Thread(target=self.extract_text, daemon=True).start()

    def extract_text(self):
        start_time = time.time()
        total_files = len(self.extract_file_paths)
        self.extract_progress_var.set(0)
        extracted_texts = set()  # Sử dụng set để loại bỏ trùng lặp

        # Xóa console chính trước khi bắt đầu
        self.extract_log_text.config(state='normal')
        self.extract_log_text.delete("1.0", tk.END)
        self.extract_log_text.config(state='disabled')

        for i, path in enumerate(self.extract_file_paths, 1):
            self.log(self.extract_status_log, f"📄 Đang xử lý file: {os.path.basename(path)}")
            try:
                wb = load_workbook(filename=path, read_only=True)
                sheets_to_process = wb.sheetnames if self.extract_sheet.get() == "Tất cả" else [self.extract_sheet.get()]

                for idx, sheet_name in enumerate(sheets_to_process, 1):
                    self.log(self.extract_status_log, f"   📝 Sheet: {sheet_name} ({idx}/{len(sheets_to_process)})")
                    ws = wb[sheet_name]

                    for row in ws.iter_rows():
                        for cell in row:
                            if isinstance(cell.value, str) and self.is_valid_text(cell.value):
                                # Xử lý ngắt dòng trong chuỗi
                                cleaned_text = cell.value.strip().replace('\n', '\\n')
                                extracted_texts.add(cleaned_text)

                self.extract_progress_var.set(i / total_files * 100)
            except Exception as e:
                self.log(self.extract_status_log, f"❌ Lỗi file {os.path.basename(path)}: {e}")

        # Hiển thị danh sách text trong console chính
        self.extract_log_text.config(state='normal')
        self.extract_log_text.delete("1.0", tk.END)
        for text in sorted(extracted_texts):  # Sắp xếp để dễ đọc
            self.extract_log_text.insert(tk.END, f"{text}\n")
        self.extract_log_text.config(state='disabled')

        # Ghi vào file translations.json
        translation_dict = {text: translator.translate(text) for text in extracted_texts}
        try:
            with open("translations.json", "w", encoding="utf-8") as f:
                json.dump(translation_dict, f, ensure_ascii=False, indent=2)
            self.log(self.extract_status_log, "✅ Đã lưu dictionary vào translations.json")
        except Exception as e:
            self.log(self.extract_status_log, f"❌ Lỗi khi lưu translations.json: {e}")

        # Ghi vào file Tescase_dictionary.py
        try:
            with open("Tescase_dictionary.py", "w", encoding="utf-8") as f:
                f.write("testCase_dict = {\n")
                for text, translated in translation_dict.items():
                    # Thoát các ký tự đặc biệt để đảm bảo cú pháp Python hợp lệ
                    text = text.replace('"', '\\"').replace('\n', '\\n')
                    translated = translated.replace('"', '\\"').replace('\n', '\\n')
                    f.write(f'    "{text}": "{translated}",\n')
                f.write("}\n")
            self.log(self.extract_status_log, "✅ Đã lưu dictionary vào Tescase_dictionary.py")
        except Exception as e:
            self.log(self.extract_status_log, f"❌ Lỗi khi lưu Tescase_dictionary.py: {e}")

        elapsed = time.time() - start_time
        minutes = int(elapsed // 60)
        seconds = elapsed % 60
        self.log(self.extract_status_log, f"🕒 Trích xuất hoàn tất trong {minutes:02d}:{seconds:05.2f}")
        messagebox.showinfo("✅ Hoàn tất", f"Đã trích xuất {len(extracted_texts)} chuỗi từ {total_files} file.")

    def start_translation(self):
        if not self.translate_file_paths:
            messagebox.showerror("Thiếu thông tin", "Vui lòng chọn ít nhất một file Excel để dịch.")
            return
        threading.Thread(target=self.translate_files, daemon=True).start()

    def translate_files(self):
        start_time = time.time()
        total_files = len(self.translate_file_paths)
        self.translate_progress_var.set(0)

        for i, path in enumerate(self.translate_file_paths, 1):
            self.log(self.translate_log_text, f"📄 Đang xử lý file: {os.path.basename(path)}")
            try:
                wb = load_workbook(filename=path)
                sheets_to_translate = wb.sheetnames if self.translate_sheet.get() == "Tất cả" else [self.translate_sheet.get()]

                for idx, sheet_name in enumerate(sheets_to_translate, 1):
                    self.log(self.translate_log_text, f"   📝 Sheet: {sheet_name} ({idx}/{len(sheets_to_translate)})")
                    ws = wb[sheet_name]

                    for row in ws.iter_rows():
                        for cell in row:
                            if isinstance(cell.value, str) and cell.value.strip():
                                original_text = cell.value.strip()
                                translated = translator.translate(original_text)
                                if translated != original_text:
                                    cell.value = translated

                base_dir = os.path.dirname(path)
                base_name = os.path.splitext(os.path.basename(path))[0] + "_translated"
                save_path = self.get_unique_filename(base_dir, base_name, ".xlsx")
                wb.save(save_path)
                self.log(self.translate_log_text, f"✅ Lưu thành công: {os.path.basename(save_path)}")
            except Exception as e:
                self.log(self.translate_log_text, f"❌ Lỗi file {os.path.basename(path)}: {e}")

            self.translate_progress_var.set(i / total_files * 100)

        elapsed = time.time() - start_time
        minutes = int(elapsed // 60)
        seconds = elapsed % 60
        self.log(self.translate_log_text, f"🕒 Dịch hoàn tất trong {minutes:02d}:{seconds:05.2f}")
        messagebox.showinfo("✅ Hoàn tất", f"Đã xử lý {total_files} file thành công.")

if __name__ == "__main__":
    app_root = TkinterDnD.Tk()
    style = Style("flatly")
    ExcelTranslateApp(app_root)
    app_root.mainloop()