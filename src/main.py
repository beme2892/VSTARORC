"""
VSTARORC — OCR Trích xuất mã (Đã tối ưu trích xuất số)
"""
import os
import re
import sys
import json
import shutil
import tempfile
import threading
import webbrowser
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pytesseract
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

try:
    from paddleocr import PaddleOCR
    PADDLE_AVAILABLE = True
except ImportError:
    PADDLE_AVAILABLE = False

# ============ ĐƯỜNG DẪN & CẤU HÌNH ============
def resource_path(relative):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative)
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)

CONFIG_FILE = os.path.join(os.path.dirname(sys.executable), "vstarorc_config.json")

def get_saved_api_key():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f).get("gemini_api_key", "")
        except: return ""
    return ""

def save_api_key(key):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump({"gemini_api_key": key}, f)
        return True
    except: return False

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
    _gemini_configured = False

    @classmethod
    def paddle_ai(cls, img_path):
        if not PADDLE_AVAILABLE: raise RuntimeError("Chưa cài PaddleOCR.")
        if cls._paddle_reader is None:
            cls._paddle_reader = PaddleOCR(lang='en', use_angle_cls=True, show_log=False)
        result = cls._paddle_reader.ocr(img_path, cls=True)
        lines = [line[1][0] for line in result[0]] if result and result[0] else []
        return " ".join(lines).strip()

    @classmethod
    def tesseract(cls, img_path):
        return pytesseract.image_to_string(Image.open(img_path), lang="eng").strip()

    @classmethod
    def gemini(cls, img_path):
        key = get_saved_api_key()
        if not key: raise RuntimeError("Chưa có API Key.")
        try:
            import google.generativeai as genai
        except ImportError: raise RuntimeError("Lỗi thư viện AI.")
        if not cls._gemini_configured:
            genai.configure(api_key=key)
            cls._gemini_configured = True
        model = genai.GenerativeModel("gemini-1.5-flash")
        prompt = "Đọc chính xác các ký tự chữ và số trong ảnh. Chỉ trả về kết quả, không giải thích."
        res = model.generate_content([prompt, Image.open(img_path)])
        return (res.text or "").strip()

# ============ LOGIC TRÍCH XUẤT ĐÃ TỐI ƯU ============
def extract_code(text, prefix):
    """Trích xuất chính xác các con số nằm ngay sau tiền tố."""
    if not text: return "", "Không đọc được chữ"
    if not prefix: return "", "Chưa cấu hình tiền tố"
    
    # Chuyển tiền tố người dùng nhập thành Regex (bỏ qua khoảng trắng, không phân biệt hoa thường)
    # Ví dụ: "RL9" -> r"R\s*L\s*9"
    search_pattern = r"\s*".join([re.escape(char) for char in prefix])
    
    # Tìm tiền tố trong text gốc (không phân biệt hoa thường)
    # Bỏ qua các ký tự đặc biệt, chỉ tìm tiền tố và phần số ngay sau nó
    # Regex: Tìm tiền tố + (khoảng trắng hoặc dấu gạch ngang) + (các con số)
    pattern = search_pattern + r"[\s\-]*(\d+)"
    
    match = re.search(pattern, text, re.IGNORECASE)
    
    if match:
        # Lấy nhóm số đầu tiên (nhóm 1)
        digits = match.group(1)
        return digits, "Thành công"
    else:
        return "", f"Không tìm thấy mã {prefix} kèm số"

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
        self.root.title("VSTARORC — OCR Trích xuất Mã")
        self.root.geometry("900x740")
        self.root.configure(bg="#f5f5f5")
        
        self.image_paths = []
        self.results = []
        self._stop_flag = False
        self._build_ui()

    def _build_ui(self):
        header = tk.Frame(self.root, bg="#f5f5f5")
        header.pack(fill="x", pady=5, padx=10)
        tk.Label(header, text="📷 VSTARORC", font=("Segoe UI", 14, "bold"), bg="#f5f5f5", fg="#2c3e50").pack(side="left")
        
        has_key = bool(get_saved_api_key())
        btn_text = "✅ Đã kết nối AI (Đổi Key)" if has_key else "⚙️ Cài API Key & Hướng dẫn"
        btn_color = "#27ae60" if has_key else "#8e44ad"
        tk.Button(header, text=btn_text, command=self.setup_api_key, bg=btn_color, fg="white", font=("Segoe UI", 9, "bold"), relief="flat").pack(side="right")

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

        f_code = tk.LabelFrame(self.root, text=" Cấu hình Tiền tố Mã (Chỉ đọc số đằng sau) ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"), fg="#c0392b")
        f_code.pack(fill="x", padx=10, pady=5)
        r_c1 = tk.Frame(f_code, bg="#f5f5f5"); r_c1.pack(fill="x", padx=5, pady=3)
        tk.Label(r_c1, text="Mã VIN:", bg="#f5f5f5", font=("Segoe UI", 9), width=12, anchor="w").pack(side="left")
        self.vin_prefix_var = tk.StringVar(value="RL9")
        tk.Entry(r_c1, textvariable=self.vin_prefix_var, width=20, font=("Consolas", 10)).pack(side="left", padx=3)
        
        r_c2 = tk.Frame(f_code, bg="#f5f5f5"); r_c2.pack(fill="x", padx=5, pady=3)
        tk.Label(r_c2, text="Mã Động cơ:", bg="#f5f5f5", font=("Segoe UI", 9), width=12, anchor="w").pack(side="left")
        self.engine_prefix_var = tk.StringVar(value="HFT60V800WC2")
        tk.Entry(r_c2, textvariable=self.engine_prefix_var, width=20, font=("Consolas", 10)).pack(side="left", padx=3)

        f_cfg = tk.LabelFrame(self.root, text=" Cấu hình Chung ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_cfg.pack(fill="x", padx=10, pady=5)
        r1 = tk.Frame(f_cfg, bg="#f5f5f5"); r1.pack(fill="x", padx=5, pady=3)
        tk.Label(r1, text="Engine:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        
        self.engine_var = tk.StringVar(value="gemini" if has_key else "paddle_ai")
        ttk.Combobox(r1, textvariable=self.engine_var, width=15, state="readonly",
                     values=["gemini", "paddle_ai", "tesseract"]).pack(side="left", padx=3)

        self.export_only_var = tk.BooleanVar(value=False)
        tk.Checkbutton(r1, text="⚠️ Chỉ xuất Excel", variable=self.export_only_var, 
                       bg="#f5f5f5", fg="#d35400", font=("Segoe UI", 9, "bold")).pack(side="left", padx=20)

        r2 = tk.Frame(f_cfg, bg="#f5f5f5"); r2.pack(fill="x", padx=5, pady=3)
        tk.Label(r2, text="Lưu tại:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        self.outdir_var = tk.StringVar()
        tk.Entry(r2, textvariable=self.outdir_var, width=45).pack(side="left", padx=3)
        tk.Button(r2, text="Chọn...", command=self.select_outdir, bg="#16a085", fg="white", relief="flat").pack(side="left")

        f_list = tk.LabelFrame(self.root, text=" Kết quả ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_list.pack(fill="both", expand=True, padx=10, pady=3)
        cols = ("STT", "File gốc", "Nội dung OCR", "Tên mới / Cảnh báo")
        self.tree = ttk.Treeview(f_list, columns=cols, show="headings", height=7)
        for c, w in zip(cols, (40, 200, 300, 250)):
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

    def setup_api_key(self):
        win = tk.Toplevel(self.root)
        win.title("Hướng dẫn lấy API Key AI Miễn Phí")
        win.geometry("600x600")
        win.configure(bg="white")
        
        tk.Label(win, text="CÁC BƯỚC LẤY API KEY MIỄN PHÍ", font=("Segoe UI", 14, "bold"), bg="white", fg="#c0392b").pack(pady=10)
        
        steps = (
            "1. Bấm nút 'Mở trang Google AI Studio' bên dưới.\n"
            "2. Đăng nhập bằng tài khoản Gmail của bạn.\n"
            "3. Bấm nút 'Create API key' màu xanh.\n"
            "4. Copy đoạn mã dài (dạng AIzaSy...).\n"
            "5. Quay lại đây, dán vào ô bên dưới và bấm Lưu."
        )
        tk.Label(win, text=steps, justify="left", bg="white", font=("Segoe UI", 11)).pack(pady=10, padx=20)

        tk.Button(win, text="🌐 Mở trang Google AI Studio", 
                  command=lambda: webbrowser.open("https://aistudio.google.com/app/apikey"),
                  bg="#DB4437", fg="white", font=("Segoe UI", 11, "bold"), relief="flat", width=25, height=2).pack(pady=10)

        tk.Label(win, text="Ảnh minh họa:", bg="white", font=("Segoe UI", 10, "italic")).pack()
        try:
            import urllib.request
            gif_url = "https://media.giphy.com/media/v1.Y2lkPTc5MGI3NjExcW40dWp1N3Z0ZTV1Z3R5cTZ6ZmF5Znd6NHYyMm4xNnd2MXp5dWZ2dyZlcD12MV9pbnRlcm5hbF9naWZfYnlfaWQmY3Q9Zw/3o7TKSjRrfIPjeiVyM/giphy.gif"
            urllib.request.urlretrieve(gif_url, "temp_guide.gif")
            frames = []
            i = 0
            while True:
                try:
                    frames.append(tk.PhotoImage(file="temp_guide.gif", format=f"gif -index {i}"))
                    i += 1
                except tk.TclError: break
            if frames:
                lbl = tk.Label(win, bg="white")
                lbl.pack(pady=5)
                def animate(idx=0):
                    lbl.config(image=frames[idx])
                    win.after(100, animate, (idx + 1) % len(frames))
                animate()
        except Exception:
            pass

        f_input = tk.Frame(win, bg="white")
        f_input.pack(pady=10)
        tk.Label(f_input, text="Dán API Key của bạn:", bg="white", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.key_entry = tk.Entry(f_input, width=35, font=("Consolas", 10))
        self.key_entry.pack(side="left", padx=5)
        
        current = get_saved_api_key()
        if current: self.key_entry.insert(0, current)

        def do_save():
            key = self.key_entry.get().strip()
            if save_api_key(key):
                messagebox.showinfo("Thành công", "Đã lưu API Key! Phần mềm sẽ tự động dùng AI.", parent=win)
                self.engine_var.set("gemini")
                win.destroy()
            else:
                messagebox.showerror("Lỗi", "Không thể lưu file cấu hình.", parent=win)

        tk.Button(win, text="💾 Lưu API Key", command=do_save, bg="#27ae60", fg="white", font=("Segoe UI", 11, "bold"), width=15, relief="flat").pack(pady=5)

    def select_files(self):
        files = filedialog.askopenfilenames(title="Chọn ảnh", filetypes=[("Image files", " ".join(f"*{e}" for e in SUPPORTED_EXT))])
        for f in files:
            if f not in self.image_paths: self.image_paths.append(f)
        self.refresh_tree()

    def select_folder_recursive(self):
        folder = filedialog.askdirectory(title="Chọn thư mục")
        if folder:
            for f in scan_folder(folder, True):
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
        vin_p = self.vin_prefix_var.get().strip()
        eng_p = self.engine_prefix_var.get().strip()
        if not vin_p and not eng_p:
            messagebox.showwarning("Lỗi", "Vui lòng nhập ít nhất 1 tiền tố mã.")
            return

        outdir = self.outdir_var.get().strip()
        is_export_only = self.export_only_var.get()
        
        if not is_export_only and not outdir:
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
        
        threading.Thread(target=self._process_worker, args=(outdir, vin_p, eng_p, is_export_only), daemon=True).start()

    def stop_processing(self):
        self._stop_flag = True

    def _process_worker(self, outdir, vin_p, eng_p, is_export_only):
        engine = self.engine_var.get()
        total = len(self.image_paths)
        
        for idx, path in enumerate(self.image_paths):
            if self._stop_flag: break
            fname = os.path.basename(path)
            self.root.after(0, lambda i=idx, f=fname: self.status.config(text=f"Đang xử lý ({i+1}/{total}): {f}"))
            
            try:
                if engine == "gemini": raw_text = OCREngines.gemini(path)
                elif engine == "paddle_ai": raw_text = OCREngines.paddle_ai(path)
                else: raw_text = OCREngines.tesseract(path)
            except Exception as e:
                raw_text = f"LỖI OCR: {e}"
                
            vin_digits, vin_msg = extract_code(raw_text, vin_p) if vin_p else ("", "Không cấu hình")
            eng_digits, eng_msg = extract_code(raw_text, eng_p) if eng_p else ("", "Không cấu hình")

            final_name = "unknown"
            warning_msg = "OK"
            
            if vin_digits:
                final_name = f"VIN_{vin_digits}"
                warning_msg = "Thành công (VIN)"
            elif eng_digits:
                final_name = f"ENG_{eng_digits}"
                warning_msg = "Thành công (Động cơ)"
            else:
                if "LỖI" in raw_text:
                    warning_msg = raw_text
                elif vin_msg != "Không cấu hình" or eng_msg != "Không cấu hình":
                    warning_msg = f"Lỗi: {vin_msg if vin_msg != 'Không cấu hình' else eng_msg}"
                else:
                    warning_msg = "Không có tiền tố nào được cấu hình"

            ext = os.path.splitext(path)[1].lower() or ".jpg"
            new_path = path
            
            if not is_export_only and final_name != "unknown":
                try:
                    dest = unique_path(outdir, final_name, ext)
                    shutil.copy2(path, dest)
                    new_path = dest
                except Exception: pass
                
            self.results.append({
                "old_name": fname, "new_path": new_path,
                "new_name": final_name, "raw_text": raw_text,
                "warning": warning_msg, "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            self.root.after(0, lambda i=idx, r=self.results[-1]: self._update_row(i, r))
            self.root.after(0, lambda v=idx+1: self.progress.configure(value=v))
            
        self.root.after(0, self._done)

    def _update_row(self, idx, result):
        children = self.tree.get_children()
        if idx < len(children):
            display_text = f"{result['new_name']} - {result['warning']}"
            self.tree.item(children[idx], values=(idx + 1, result["old_name"], (result["raw_text"][:80] or "").replace("\n", " "), display_text))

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
        headers = ["STT", "Tên file gốc", "CẢNH BÁO", "Tên file mới", "Nội dung OCR", "Thời gian"]
        ws.append(headers)
        
        fill = PatternFill("solid", fgColor="3498DB")
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
            
        for i, r in enumerate(self.results, 1):
            ws.append([i, r["old_name"], r["warning"], r["new_name"], r["raw_text"], r["time"]])
            status_cell = ws.cell(row=i+1, column=3)
            if "Lỗi" in r["warning"] or "Không tìm thấy" in r["warning"]:
                status_cell.font = Font(color="E74C3C", bold=True)
            else:
                status_cell.font = Font(color="27AE60", bold=True)
            
        ws.column_dimensions['A'].width = 6
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 35
        ws.column_dimensions['D'].width = 25
        ws.column_dimensions['E'].width = 50
        ws.freeze_panes = "A2"
        
        try:
            wb.save(save_path)
            messagebox.showinfo("OK", "Đã xuất Excel thành công!")
        except Exception as e:
            messagebox.showerror("Lỗi", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = OCRApp(root)
    root.mainloop()
