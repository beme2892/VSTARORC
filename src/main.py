"""
VSTARORC — OCR Đổi tên ảnh (Tích hợp AI Offline PaddleOCR)
"""
import os
import re
import sys
import shutil
import tempfile
import threading
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pytesseract
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import pyperclip

# Khai báo thư viện AI (PaddleOCR) - Sẽ tự động tải khi chạy lần đầu
try:
    from paddleocr import PaddleOCR
    PADDLE_AVAILABLE = True
except ImportError:
    PADDLE_AVAILABLE = False

# ============ ĐƯỜNG DẪN TÀI NGUYÊN ============
def resource_path(relative):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative)
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)

_tess_candidates = [
    resource_path(os.path.join("tesseract_portable", "tesseract.exe")),
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
]
for _p in _tess_candidates:
    if os.path.exists(_p):
        pytesseract.pytesseract.tesseract_cmd = _p
        break

SUPPORTED_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".gif")

# ============ ENGINE OCR ============
class OCREngines:
    _paddle_reader = None

    @classmethod
    def paddle_ai(cls, img_path):
        """Sử dụng AI PaddleOCR (Offline, siêu chuẩn cho mã code)"""
        if not PADDLE_AVAILABLE:
            raise RuntimeError("Chưa cài đặt PaddleOCR.")
            
        if cls._paddle_reader is None:
            # Lần đầu chạy sẽ hơi chậm do tải model
            cls._paddle_reader = PaddleOCR(lang='en', use_angle_cls=True, show_log=False)
            
        result = cls._paddle_reader.ocr(img_path, cls=True)
        text_lines = []
        if result and result[0]:
            for line in result[0]:
                text_lines.append(line[1][0]) # Lấy text
        return " ".join(text_lines).strip()

    @classmethod
    def tesseract(cls, img_path):
        """Dự phòng nếu AI lỗi"""
        img = Image.open(img_path)
        return pytesseract.image_to_string(img, lang="eng").strip()

# ============ LOGIC ĐẶT TÊN ============
def fix_ocr_errors(text):
    # Sửa lỗi đọc nhầm phổ biến
    text = re.sub(r'(?<=\d)O(?=\d)', '0', text)
    text = re.sub(r'(?<=\d)[Il](?=\d)', '1', text)
    return text

def generate_custom_name(text):
    if not text: return "unknown"
    clean_text = fix_ocr_errors(text.upper())
    clean_text = re.sub(r'[^A-Z0-9\-\s]', '', clean_text).strip()
    
    # Quy tắc RL9 -> SK.xxxx
    if "RL9" in clean_text or "RL 9" in clean_text:
        numbers = re.findall(r'\d+', clean_text)
        if numbers:
            last_digits = numbers[-1]
            suffix = last_digits[-4:] if len(last_digits) >= 4 else last_digits.zfill(4)
            return f"SK.{suffix}"
        return "SK.Unknown"

    # Quy tắc dấu - -> SM.xxxx
    if "-" in clean_text:
        parts = clean_text.split("-")
        after_dash = parts[-1].strip()
        digits = re.sub(r'[^0-9]', '', after_dash)
        if digits:
            return f"SM.{digits}"
        return "SM.Unknown"

    return clean_text.replace(" ", "_")[:50]

def unique_path(folder, name, ext):
    path = os.path.join(folder, f"{name}{ext}")
    i = 1
    while os.path.exists(path):
        path = os.path.join(folder, f"{name}_{i}{ext}")
        i += 1
    return path

def scan_folder(folder, recursive=True):
    found = []
    if recursive:
        for root, _, files in os.walk(folder):
            for f in files:
                if f.lower().endswith(SUPPORTED_EXT):
                    found.append(os.path.join(root, f))
    else:
        for f in os.listdir(folder):
            full = os.path.join(folder, f)
            if os.path.isfile(full) and f.lower().endswith(SUPPORTED_EXT):
                found.append(full)
    return sorted(found)

# ============ ỨNG DỤNG CHÍNH ============
class OCRApp:
    def __init__(self, root):
        self.root = root
        root.title("VSTARORC — OCR Đổi tên ảnh (Tích hợp AI)")
        root.geometry("850x650")
        root.minsize(750, 550)
        root.configure(bg="#f5f5f5")
        self.image_paths = []
        self.results = []
        self._stop_flag = False
        self._build_ui()

    def _build_ui(self):
        tk.Label(self.root, text="📷 VSTARORC — Tích hợp AI Đọc Chữ Offline", 
                 font=("Segoe UI", 14, "bold"), bg="#f5f5f5", fg="#2c3e50").pack(pady=5)

        f_add = tk.Frame(self.root, bg="#f5f5f5")
        f_add.pack(pady=3)
        for txt, cmd, color in [
            ("📁 Thêm ảnh", self.select_files, "#3498db"),
            ("📂 Thêm thư mục", self.select_folder_recursive, "#9b59b6"),
            ("🗑️ Xóa DS", self.clear_list, "#e74c3c"),
        ]:
            tk.Button(f_add, text=txt, command=cmd, bg=color, fg="white",
                      font=("Segoe UI", 9, "bold"), width=18, height=1,
                      relief="flat").pack(side="left", padx=3)

        f_cfg = tk.LabelFrame(self.root, text=" Cấu hình ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_cfg.pack(fill="x", padx=10, pady=5)
        
        r1 = tk.Frame(f_cfg, bg="#f5f5f5"); r1.pack(fill="x", padx=5, pady=3)
        tk.Label(r1, text="Engine:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        
        self.engine_var = tk.StringVar(value="paddle_ai" if PADDLE_AVAILABLE else "tesseract")
        ttk.Combobox(r1, textvariable=self.engine_var, width=15, state="readonly",
                     values=["paddle_ai", "tesseract"]).pack(side="left", padx=3)
        
        if PADDLE_AVAILABLE:
            tk.Label(r1, text="✅ Đang dùng AI Nội bộ (Siêu chuẩn)", bg="#27ae60", fg="white", font=("Segoe UI", 8)).pack(side="left", padx=10)
        else:
            tk.Label(r1, text="⚠️ Chưa cài PaddleOCR, dùng Tesseract", bg="#e67e22", fg="white", font=("Segoe UI", 8)).pack(side="left", padx=10)

        r2 = tk.Frame(f_cfg, bg="#f5f5f5"); r2.pack(fill="x", padx=5, pady=3)
        tk.Label(r2, text="Lưu tại:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        self.outdir_var = tk.StringVar()
        tk.Entry(r2, textvariable=self.outdir_var, width=40).pack(side="left", padx=3)
        tk.Button(r2, text="Chọn...", command=self.select_outdir, bg="#16a085", fg="white", relief="flat").pack(side="left")

        r3 = tk.Frame(f_cfg, bg="#f5f5f5"); r3.pack(fill="x", padx=5, pady=3)
        self.mode_var = tk.StringVar(value="copy")
        tk.Label(r3, text="Chế độ:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        tk.Radiobutton(r3, text="Copy", variable=self.mode_var, value="copy", bg="#f5f5f5").pack(side="left", padx=3)
        tk.Radiobutton(r3, text="Move", variable=self.mode_var, value="move", bg="#f5f5f5").pack(side="left", padx=3)
        tk.Radiobutton(r3, text="Đổi tên tại chỗ", variable=self.mode_var, value="rename_only", bg="#f5f5f5").pack(side="left", padx=3)

        f_list = tk.LabelFrame(self.root, text=" Danh sách ảnh ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_list.pack(fill="both", expand=True, padx=10, pady=3)
        cols = ("STT", "File gốc", "Nội dung OCR", "Tên mới")
        self.tree = ttk.Treeview(f_list, columns=cols, show="headings", height=6)
        for c, w in zip(cols, (40, 200, 300, 200)):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, anchor="w")
            
        tree_frame = tk.Frame(f_list)
        tree_frame.pack(fill="both", expand=True, side="left")
        ysb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        ysb.pack(side="right", fill="y")
        xsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        xsb.pack(side="bottom", fill="x")
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree.pack(fill="both", expand=True)

        f_act = tk.Frame(self.root, bg="#f5f5f5")
        f_act.pack(fill="x", padx=10, pady=5)
        self.progress = ttk.Progressbar(f_act, mode="determinate")
        self.progress.pack(fill="x", pady=3)
        self.status = tk.Label(f_act, text="Sẵn sàng", bg="#f5f5f5", fg="#7f8c8d", font=("Segoe UI", 9))
        self.status.pack()
        
        btn_row = tk.Frame(f_act, bg="#f5f5f5"); btn_row.pack(pady=3)
        self.btn_run = tk.Button(btn_row, text="▶ BẮT ĐẦU", command=self.start_processing, bg="#27ae60", fg="white", font=("Segoe UI", 10, "bold"), width=15, height=1, relief="flat")
        self.btn_run.pack(side="left", padx=3)
        self.btn_stop = tk.Button(btn_row, text="⏹ Dừng", command=self.stop_processing, bg="#c0392b", fg="white", font=("Segoe UI", 10, "bold"), width=10, height=1, relief="flat", state="disabled")
        self.btn_stop.pack(side="left", padx=3)
        self.btn_export = tk.Button(btn_row, text="📊 Xuất Excel", command=self.export_excel, bg="#f39c12", fg="white", font=("Segoe UI", 10, "bold"), width=18, height=1, relief="flat", state="disabled")
        self.btn_export.pack(side="left", padx=3)

    def select_files(self):
        files = filedialog.askopenfilenames(title="Chọn ảnh", filetypes=[("Image files", " ".join(f"*{e}" for e in SUPPORTED_EXT))])
        for f in files:
            if f not in self.image_paths: self.image_paths.append(f)
        self.refresh_tree()

    def select_folder_recursive(self):
        folder = filedialog.askdirectory(title="Chọn thư mục")
        if folder:
            found = scan_folder(folder, recursive=True)
            for f in found:
                if f not in self.image_paths: self.image_paths.append(f)
            self.refresh_tree()

    def clear_list(self):
        self.image_paths.clear(); self.results.clear()
        self.refresh_tree()
        self.btn_export.config(state="disabled")

    def select_outdir(self):
        d = filedialog.askdirectory(title="Chọn thư mục lưu")
        if d: self.outdir_var.set(d)

    def refresh_tree(self):
        for i in self.tree.get_children(): self.tree.delete(i)
        for idx, p in enumerate(self.image_paths, 1):
            self.tree.insert("", "end", values=(idx, os.path.basename(p), "", ""))

    def start_processing(self):
        if not self.image_paths: return
        outdir = self.outdir_var.get().strip()
        if self.mode_var.get() != "rename_only" and not outdir:
            outdir = os.path.join(os.path.dirname(self.image_paths[0]), "output_renamed")
            self.outdir_var.set(outdir)
        if outdir: os.makedirs(outdir, exist_ok=True)
        
        self._stop_flag = False
        self.btn_run.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.btn_export.config(state="disabled")
        self.progress["maximum"] = len(self.image_paths)
        self.progress["value"] = 0
        self.results.clear()
        threading.Thread(target=self._process_worker, args=(outdir,), daemon=True).start()

    def stop_processing(self):
        self._stop_flag = True

    def _process_worker(self, outdir):
        engine = self.engine_var.get()
        mode = self.mode_var.get()
        total = len(self.image_paths)
        
        for idx, path in enumerate(self.image_paths):
            if self._stop_flag: break
            fname = os.path.basename(path)
            self.root.after(0, lambda i=idx, f=fname: self.status.config(text=f"Đang xử lý ({i+1}/{total}): {f}"))
            
            try:
                if engine == "paddle_ai":
                    raw_text = OCREngines.paddle_ai(path)
                else:
                    raw_text = OCREngines.tesseract(path)
            except Exception as e:
                raw_text = f"LỖI: {e}"
                
            new_name = generate_custom_name(raw_text)
            ext = os.path.splitext(path)[1].lower() or ".jpg"
            
            try:
                if mode == "rename_only":
                    dest = unique_path(os.path.dirname(path), new_name, ext)
                    if dest != path: os.rename(path, dest)
                else:
                    dest = unique_path(outdir, new_name, ext)
                    if mode == "move": shutil.move(path, dest)
                    else: shutil.copy2(path, dest)
            except Exception:
                dest = path
                
            self.results.append({
                "old_name": fname, "old_path": path,
                "new_name": os.path.basename(dest), "new_path": dest,
                "text": raw_text, "engine": engine,
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            self.root.after(0, lambda i=idx, r=self.results[-1]: self._update_row(i, r))
            self.root.after(0, lambda v=idx+1: self.progress.configure(value=v))
            
        self.root.after(0, self._done)

    def _update_row(self, idx, result):
        children = self.tree.get_children()
        if idx < len(children):
            self.tree.item(children[idx], values=(idx + 1, result["old_name"], (result["text"][:150] or "").replace("\n", " "), result["new_name"]))

    def _done(self):
        self.btn_run.config(state="normal")
        self.btn_stop.config(state="disabled")
        if self.results: self.btn_export.config(state="normal")
        self.status.config(text=f"✅ Hoàn tất: {len(self.results)} ảnh")

    def export_excel(self):
        if not self.results: return
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=f"KetQua_{datetime.now().strftime('%Y%m%d')}.xlsx")
        if not save_path: return
        wb = openpyxl.Workbook(); ws = wb.active
        ws.append(["STT", "Tên gốc", "Tên mới", "Nội dung OCR", "Đường dẫn", "Thời gian"])
        for i, r in enumerate(self.results, 1):
            ws.append([i, r["old_name"], r["new_name"], r["text"], r["new_path"], r["time"]])
        wb.save(save_path)
        messagebox.showinfo("OK", "Đã xuất Excel!")

if __name__ == "__main__":
    root = tk.Tk()
    app = OCRApp(root)
    root.mainloop()
