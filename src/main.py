"""
VSTARORC — OCR Trích xuất mã AI (Gemini & ChatGPT)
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

from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# Khai báo thư viện AI
try:
    import google.generativeai as genai
    GEMINI_AVAILABLE = True
except ImportError:
    GEMINI_AVAILABLE = False

try:
    from openai import OpenAI
    OPENAI_AVAILABLE = True
except ImportError:
    OPENAI_AVAILABLE = False

# ============ ĐƯỜNG DẪN & CẤU HÌNH ============
CONFIG_FILE = os.path.join(os.path.dirname(sys.executable), "vstarorc_config.json")

def get_saved_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except: pass
    return {"gemini_key": "", "openai_key": ""}

def save_config(data):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f)
        return True
    except: return False

SUPPORTED_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")

# ============ ENGINE OCR AI ============
class OCREngines:
    @classmethod
    def gemini(cls, img_path, api_key):
        if not GEMINI_AVAILABLE: raise RuntimeError("Chưa cài google-generativeai.")
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel("gemini-1.5-flash")
        prompt = "Đọc chính xác các ký tự chữ và số trong ảnh. Chỉ trả về kết quả, không giải thích."
        res = model.generate_content([prompt, Image.open(img_path)])
        return (res.text or "").strip()

    @classmethod
    def chatgpt(cls, img_path, api_key):
        if not OPENAI_AVAILABLE: raise RuntimeError("Chưa cài openai.")
        import base64
        client = OpenAI(api_key=api_key)
        with open(img_path, "rb") as image_file:
            base64_image = base64.b64encode(image_file.read()).decode('utf-8')
            
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": "Đọc chính xác các ký tự chữ và số trong ảnh. Chỉ trả về kết quả, không giải thích."},
                        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{base64_image}"}}
                    ]
                }
            ],
            max_tokens=100
        )
        return response.choices[0].message.content.strip()

# ============ LOGIC TRÍCH XUẤT & CẢNH BÁO ============
def extract_and_verify(text, prefix, is_vin=True):
    """Tìm tiền tố, ghép lại, kiểm tra độ dài và trả về (full_code, suffix, warning)"""
    if not text: return "", "", "Không đọc được chữ"
    if not prefix: return "", "", "Chưa cấu hình tiền tố"
    
    # Làm sạch text: Xóa mọi khoảng trắng, dấu gạch ngang, chuyển thành in hoa
    clean_text = re.sub(r'[\s\-]', '', text).upper()
    clean_prefix = re.sub(r'[\s\-]', '', prefix).upper()
    
    # Kiểm tra xem tiền tố có nằm trong chuỗi đọc được không
    if clean_prefix in clean_text:
        parts = clean_text.split(clean_prefix, 1)
        after_prefix = parts[1]
        
        # Chỉ lấy các ký tự chữ và số ngay sau tiền tố
        match = re.match(r'^([A-Z0-9]+)', after_prefix)
        if match:
            suffix = match.group(1)
            full_code = clean_prefix + suffix
            warning = "Thành công"
            
            # --- KIỂM TRA ĐỘ DÀI ---
            if is_vin:
                # Chuẩn VIN là 17 ký tự
                if len(full_code) != 17:
                    warning = f"CẢNH BÁO: VIN có {len(full_code)} ký tự (Chuẩn là 17)"
            else:
                # Động cơ: Cảnh báo nếu đuôi quá ngắn (dưới 4 ký tự) hoặc quá dài (trên 15 ký tự)
                if len(suffix) < 4:
                    warning = f"CẢNH BÁO: Đuôi động cơ quá ngắn ({len(suffix)} ký tự)"
                elif len(suffix) > 15:
                    warning = f"CẢNH BÁO: Đuôi động cơ quá dài ({len(suffix)} ký tự)"
                    
            return full_code, suffix, warning
        else:
            return "", "", "Có tiền tố nhưng không có ký tự nào phía sau"
    else:
        return "", "", f"LỖI SAI ĐỊNH DẠNG: Không tìm thấy {prefix} (Đọc được: {clean_text[:15]}...)"

def unique_path(folder, name, ext):
    path = os.path.join(folder, f"{name}{ext}")
    i = 1
    while os.path.exists(path):
        path = os.path.join(folder, f"{name}_{i}{ext}")
        i += 1
    return path

def scan_folder(folder):
    found = []
    for root, _, files in os.walk(folder):
        for f in files:
            if f.lower().endswith(SUPPORTED_EXT):
                found.append(os.path.join(root, f))
    return sorted(found)

# ============ ỨNG DỤNG CHÍNH ============
class OCRApp:
    def __init__(self, root):
        self.root = root
        self.root.title("VSTARORC — OCR AI (Gemini & ChatGPT)")
        self.root.geometry("900x720")
        self.root.configure(bg="#f5f5f5")
        
        self.image_paths = []
        self.results = []
        self._stop_flag = False
        self._build_ui()

    def _build_ui(self):
        # Header
        header = tk.Frame(self.root, bg="#f5f5f5")
        header.pack(fill="x", pady=5, padx=10)
        tk.Label(header, text="📷 VSTARORC (Trích xuất mã bằng AI)", font=("Segoe UI", 14, "bold"), bg="#f5f5f5", fg="#2c3e50").pack(side="left")
        tk.Button(header, text="⚙️ Cài đặt API Key", command=self.setup_api_keys, bg="#8e44ad", fg="white", font=("Segoe UI", 9, "bold"), relief="flat").pack(side="right")

        # Thêm file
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

        # Cấu hình tiền tố
        f_code = tk.LabelFrame(self.root, text=" Cấu hình Tiền tố Mã ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"), fg="#c0392b")
        f_code.pack(fill="x", padx=10, pady=5)
        r_c1 = tk.Frame(f_code, bg="#f5f5f5"); r_c1.pack(fill="x", padx=5, pady=3)
        tk.Label(r_c1, text="Mã VIN (K_):", bg="#f5f5f5", font=("Segoe UI", 9), width=12, anchor="w").pack(side="left")
        self.vin_prefix_var = tk.StringVar(value="RL9Y3DHL")
        tk.Entry(r_c1, textvariable=self.vin_prefix_var, width=25, font=("Consolas", 10)).pack(side="left", padx=3)
        
        r_c2 = tk.Frame(f_code, bg="#f5f5f5"); r_c2.pack(fill="x", padx=5, pady=3)
        tk.Label(r_c2, text="Mã Động cơ (M_):", bg="#f5f5f5", font=("Segoe UI", 9), width=12, anchor="w").pack(side="left")
        self.engine_prefix_var = tk.StringVar(value="HFT48V600WA10")
        tk.Entry(r_c2, textvariable=self.engine_prefix_var, width=25, font=("Consolas", 10)).pack(side="left", padx=3)

        # Cấu hình chung
        f_cfg = tk.LabelFrame(self.root, text=" Cấu hình Chung ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_cfg.pack(fill="x", padx=10, pady=5)
        r1 = tk.Frame(f_cfg, bg="#f5f5f5"); r1.pack(fill="x", padx=5, pady=3)
        tk.Label(r1, text="Engine AI:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        
        self.engine_var = tk.StringVar(value="gemini")
        ttk.Combobox(r1, textvariable=self.engine_var, width=15, state="readonly",
                     values=["gemini", "chatgpt"]).pack(side="left", padx=3)

        self.export_only_var = tk.BooleanVar(value=False)
        tk.Checkbutton(r1, text="⚠️ Chỉ xuất Excel", variable=self.export_only_var, 
                       bg="#f5f5f5", fg="#d35400", font=("Segoe UI", 9, "bold")).pack(side="left", padx=20)

        r2 = tk.Frame(f_cfg, bg="#f5f5f5"); r2.pack(fill="x", padx=5, pady=3)
        tk.Label(r2, text="Lưu tại:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        self.outdir_var = tk.StringVar()
        tk.Entry(r2, textvariable=self.outdir_var, width=45).pack(side="left", padx=3)
        tk.Button(r2, text="Chọn...", command=self.select_outdir, bg="#16a085", fg="white", relief="flat").pack(side="left")

        # Danh sách
        f_list = tk.LabelFrame(self.root, text=" Kết quả ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_list.pack(fill="both", expand=True, padx=10, pady=3)
        cols = ("STT", "File gốc", "Nội dung OCR", "Mã đã ghép / Cảnh báo")
        self.tree = ttk.Treeview(f_list, columns=cols, show="headings", height=7)
        for c, w in zip(cols, (40, 200, 250, 300)):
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

        # Thanh chạy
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

    # ============ CÀI ĐẶT API KEY ============
    def setup_api_keys(self):
        win = tk.Toplevel(self.root)
        win.title("Hướng dẫn lấy và cài đặt API Key")
        win.geometry("650x550")
        win.configure(bg="white")
        
        config = get_saved_config()

        tk.Label(win, text="CẤU HÌNH API KEY", font=("Segoe UI", 14, "bold"), bg="white", fg="#2c3e50").pack(pady=10)
        
        # Gemini
        f_gemini = tk.LabelFrame(win, text=" 1. Google Gemini (Khuyên dùng - Miễn phí) ", bg="white", font=("Segoe UI", 10, "bold"), fg="#27ae60")
        f_gemini.pack(fill="x", padx=20, pady=10)
        
        steps_gemini = (
            "Bước 1: Bấm vào nút 'Mở trang Google AI Studio' bên dưới.\n"
            "Bước 2: Đăng nhập bằng tài khoản Gmail của bạn.\n"
            "Bước 3: Nhìn sang bên trái, bấm nút 'Create API key' màu xanh.\n"
            "Bước 4: Copy đoạn mã dài hiện ra (có chữ AIza...).\n"
            "Bước 5: Dán mã đó vào ô trống bên dưới và bấm Lưu."
        )
        tk.Label(f_gemini, text=steps_gemini, justify="left", bg="white", font=("Segoe UI", 10)).pack(anchor="w", padx=10, pady=5)
        
        tk.Button(f_gemini, text="🌐 Mở trang Google AI Studio", command=lambda: webbrowser.open("https://aistudio.google.com/app/apikey"),
                  bg="#DB4437", fg="white", font=("Segoe UI", 9, "bold"), relief="flat").pack(anchor="w", padx=10, pady=5)
                  
        gemini_entry = tk.Entry(f_gemini, width=60, font=("Consolas", 10))
        gemini_entry.pack(padx=10, pady=5)
        if config.get("gemini_key"): gemini_entry.insert(0, config["gemini_key"])

        # ChatGPT
        f_gpt = tk.LabelFrame(win, text=" 2. OpenAI ChatGPT (Tốn phí - Trả theo lượt) ", bg="white", font=("Segoe UI", 10, "bold"), fg="#e67e22")
        f_gpt.pack(fill="x", padx=20, pady=10)
        
        steps_gpt = (
            "Bước 1: Bấm nút 'Mở trang OpenAI Platform' bên dưới.\n"
            "Bước 2: Đăng nhập và chọn 'API keys' ở menu bên trái.\n"
            "Bước 3: Bấm 'Create new secret key'.\n"
            "Bước 4: Copy đoạn mã (có chữ sk-...).\n"
            "Bước 5: Dán vào ô trống bên dưới và bấm Lưu."
        )
        tk.Label(f_gpt, text=steps_gpt, justify="left", bg="white", font=("Segoe UI", 10)).pack(anchor="w", padx=10, pady=5)
        
        tk.Button(f_gpt, text="🌐 Mở trang OpenAI Platform", command=lambda: webbrowser.open("https://platform.openai.com/api-keys"),
                  bg="#10a37f", fg="white", font=("Segoe UI", 9, "bold"), relief="flat").pack(anchor="w", padx=10, pady=5)
                  
        gpt_entry = tk.Entry(f_gpt, width=60, font=("Consolas", 10))
        gpt_entry.pack(padx=10, pady=5)
        if config.get("openai_key"): gpt_entry.insert(0, config["openai_key"])

        def save_keys():
            new_config = {
                "gemini_key": gemini_entry.get().strip(),
                "openai_key": gpt_entry.get().strip()
            }
            save_config(new_config)
            messagebox.showinfo("Thành công", "Đã lưu cấu hình API Key!", parent=win)
            win.destroy()

        tk.Button(win, text="💾 LƯU TẤT CẢ API KEY", command=save_keys, bg="#27ae60", fg="white", font=("Segoe UI", 12, "bold"), width=25, height=2, relief="flat").pack(pady=15)

    # ============ XỬ LÝ CHÍNH ============
    def select_files(self):
        files = filedialog.askopenfilenames(title="Chọn ảnh", filetypes=[("Image files", " ".join(f"*{e}" for e in SUPPORTED_EXT))])
        for f in files:
            if f not in self.image_paths: self.image_paths.append(f)
        self.refresh_tree()

    def select_folder_recursive(self):
        folder = filedialog.askdirectory(title="Chọn thư mục")
        if folder:
            for f in scan_folder(folder):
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

        engine = self.engine_var.get()
        config = get_saved_config()
        if engine == "gemini" and not config.get("gemini_key"):
            messagebox.showwarning("Lỗi", "Chưa có Gemini API Key.")
            return
        if engine == "chatgpt" and not config.get("openai_key"):
            messagebox.showwarning("Lỗi", "Chưa có ChatGPT API Key.")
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
        
        args = (outdir, vin_p, eng_p, is_export_only, engine, config)
        threading.Thread(target=self._process_worker, args=args, daemon=True).start()

    def stop_processing(self):
        self._stop_flag = True

    def _process_worker(self, outdir, vin_p, eng_p, is_export_only, engine, config):
        total = len(self.image_paths)
        
        for idx, path in enumerate(self.image_paths):
            if self._stop_flag: break
            fname = os.path.basename(path)
            self.root.after(0, lambda i=idx, f=fname: self.status.config(text=f"Đang xử lý ({i+1}/{total}): {f}"))
            
            try:
                if engine == "gemini": 
                    raw_text = OCREngines.gemini(path, config["gemini_key"])
                elif engine == "chatgpt": 
                    raw_text = OCREngines.chatgpt(path, config["openai_key"])
            except Exception as e:
                raw_text = f"LỖI AI: {e}"
                
            # Trích xuất VIN
            vin_full, vin_suffix, vin_msg = extract_and_verify(raw_text, vin_p, is_vin=True) if vin_p else ("", "", "Không cấu hình")
            # Trích xuất Động cơ
            eng_full, eng_suffix, eng_msg = extract_and_verify(raw_text, eng_p, is_vin=False) if eng_p else ("", "", "Không cấu hình")

            final_name = "unknown"
            final_code = ""
            warning_msg = "OK"
            
            if vin_full:
                final_code = vin_full
                final_name = f"K_{vin_suffix}" # Đổi tên ảnh VIN
                warning_msg = vin_msg
            elif eng_full:
                final_code = eng_full
                final_name = f"M_{eng_suffix}" # Đổi tên ảnh Động cơ
                warning_msg = eng_msg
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
                "new_name": final_name, "full_code": final_code,
                "raw_text": raw_text, "warning": warning_msg, 
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            self.root.after(0, lambda i=idx, r=self.results[-1]: self._update_row(i, r))
            self.root.after(0, lambda v=idx+1: self.progress.configure(value=v))
            
        self.root.after(0, self._done)

    def _update_row(self, idx, result):
        children = self.tree.get_children()
        if idx < len(children):
            display_text = f"{result['full_code']} - {result['warning']}"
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
        # Cột 4 (D) sẽ là chuỗi đã ghép, Cột 5 (E) là cảnh báo
        headers = ["STT", "Tên file gốc", "Mã đã ghép", "CẢNH BÁO", "Nội dung OCR", "Thời gian"]
        ws.append(headers)
        
        fill = PatternFill("solid", fgColor="3498DB")
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
            
        for i, r in enumerate(self.results, 1):
            ws.append([i, r["old_name"], r["full_code"], r["warning"], r["raw_text"], r["time"]])
            
            # Tô màu cột Cảnh báo (Cột D - cột 4)
            status_cell = ws.cell(row=i+1, column=4)
            if "Lỗi" in r["warning"] or "CẢNH BÁO" in r["warning"]:
                status_cell.font = Font(color="E74C3C", bold=True)
            else:
                status_cell.font = Font(color="27AE60", bold=True)
            
        ws.column_dimensions['A'].width = 6
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 30
        ws.column_dimensions['D'].width = 35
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
