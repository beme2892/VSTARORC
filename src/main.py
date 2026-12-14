"""
VSTARORC — OCR Trích xuất mã AI (Gemini 2.5 / ChatGPT)
"""
import os
import re
import sys
import json
import shutil
import threading
import webbrowser
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill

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
        try:
            genai.configure(api_key=api_key)
            # CẬP NHẬT MODEL MỚI TẠI ĐÂY ĐỂ SỬA LỖI 404
            model = genai.GenerativeModel("gemini-2.5-flash-lite")
            
            prompt = "Đọc chính xác các ký tự chữ và số trong ảnh. Chỉ trả về kết quả, không giải thích."
            res = model.generate_content([prompt, Image.open(img_path)])
            return (res.text or "").strip(), None
        except Exception as e:
            err = str(e)
            if "404" in err: return "", "LỖI: Model AI không tồn tại (Hãy cập nhật phần mềm)"
            elif "429" in err or "quota" in err.lower(): return "", "LỖI: Hết hạn mức miễn phí (Đợi 1 phút)"
            elif "API key not valid" in err: return "", "LỖI: API Key không hợp lệ"
            else: return "", f"LỖI: {err[:50]}"

    @classmethod
    def chatgpt(cls, img_path, api_key):
        if not OPENAI_AVAILABLE: raise RuntimeError("Chưa cài openai.")
        import base64
        try:
            client = OpenAI(api_key=api_key)
            with open(img_path, "rb") as f:
                base64_img = base64.b64encode(f.read()).decode('utf-8')
            response = client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[{"role": "user", "content": [
                    {"type": "text", "text": "Đọc chính xác các ký tự chữ và số trong ảnh. Chỉ trả về kết quả, không giải thích."},
                    {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{base64_img}"}}
                ]}], max_tokens=100
            )
            return response.choices[0].message.content.strip(), None
        except Exception as e:
            err = str(e)
            if "401" in err: return "", "LỖI: API Key không hợp lệ"
            elif "429" in err: return "", "LỖI: Hết hạn mức ChatGPT"
            else: return "", f"LỖI: {err[:50]}"

# ============ LOGIC TRÍCH XUẤT & KIỂM TRA ============
def extract_and_verify(text, prefix, is_vin=True):
    if not text: return "", "", "Không đọc được chữ"
    if not prefix: return "", "", "Chưa cấu hình tiền tố"
    
    clean_text = re.sub(r'[\s\-]', '', text).upper()
    clean_prefix = re.sub(r'[\s\-]', '', prefix).upper()
    
    if clean_prefix in clean_text:
        parts = clean_text.split(clean_prefix, 1)
        after_prefix = parts[1]
        
        # Bắt cả chữ và số ngay sau tiền tố
        match = re.match(r'^([A-Z0-9]+)', after_prefix)
        if match:
            suffix = match.group(1)
            full_code = clean_prefix + suffix
            warning = "Thành công"
            
            if is_vin:
                if len(full_code) != 17:
                    warning = f"CẢNH BÁO: VIN có {len(full_code)} ký tự (Chuẩn là 17)"
            else:
                if len(suffix) < 4:
                    warning = f"CẢNH BÁO: Đuôi động cơ quá ngắn ({len(suffix)} ký tự)"
                elif len(suffix) > 15:
                    warning = f"CẢNH BÁO: Đuôi động cơ quá dài ({len(suffix)} ký tự)"
                    
            return full_code, suffix, warning
        else:
            return "", "", "Có tiền tố nhưng không có ký tự phía sau"
    else:
        return "", "", f"LỖI: Không tìm thấy {prefix} (Đọc được: {clean_text[:15]})"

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
        self.root.title("VSTARORC — OCR AI (Bản hoàn thiện)")
        self.root.geometry("920x720")
        self.root.configure(bg="#f5f5f5")
        self.image_paths = []
        self.results = []
        self._stop_flag = False
        self._build_ui()

    def _build_ui(self):
        header = tk.Frame(self.root, bg="#f5f5f5")
        header.pack(fill="x", pady=5, padx=10)
        tk.Label(header, text="📷 VSTARORC", font=("Segoe UI", 14, "bold"), bg="#f5f5f5", fg="#2c3e50").pack(side="left")
        tk.Button(header, text="⚙️ Cài đặt API Key", command=self.setup_api_keys, bg="#8e44ad", fg="white", font=("Segoe UI", 9, "bold"), relief="flat").pack(side="right")

        f_add = tk.Frame(self.root, bg="#f5f5f5")
        f_add.pack(pady=3)
        for txt, cmd, color in [
            ("📁 Thêm ảnh", self.select_files, "#3498db"),
            ("📂 Thêm thư mục", self.select_folder_recursive, "#9b59b6"),
            ("🗑️ Xóa DS", self.clear_list, "#e74c3c"),
        ]:
            tk.Button(f_add, text=txt, command=cmd, bg=color, fg="white", font=("Segoe UI", 9, "bold"), width=18, height=1, relief="flat").pack(side="left", padx=3)

        f_code = tk.LabelFrame(self.root, text=" Cấu hình Tiền tố Mã ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"), fg="#c0392b")
        f_code.pack(fill="x", padx=10, pady=5)
        r_c1 = tk.Frame(f_code, bg="#f5f5f5"); r_c1.pack(fill="x", padx=5, pady=3)
        tk.Label(r_c1, text="Mã VIN:", bg="#f5f5f5", font=("Segoe UI", 9), width=12, anchor="w").pack(side="left")
        self.vin_prefix_var = tk.StringVar(value="RL9Y3DHL")
        tk.Entry(r_c1, textvariable=self.vin_prefix_var, width=25, font=("Consolas", 10)).pack(side="left", padx=3)
        
        r_c2 = tk.Frame(f_code, bg="#f5f5f5"); r_c2.pack(fill="x", padx=5, pady=3)
        tk.Label(r_c2, text="Mã Động cơ:", bg="#f5f5f5", font=("Segoe UI", 9), width=12, anchor="w").pack(side="left")
        self.engine_prefix_var = tk.StringVar(value="HFT48V600WA10")
        tk.Entry(r_c2, textvariable=self.engine_prefix_var, width=25, font=("Consolas", 10)).pack(side="left", padx=3)

        f_cfg = tk.LabelFrame(self.root, text=" Cấu hình Chung ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_cfg.pack(fill="x", padx=10, pady=5)
        r1 = tk.Frame(f_cfg, bg="#f5f5f5"); r1.pack(fill="x", padx=5, pady=3)
        tk.Label(r1, text="Engine AI:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        self.engine_var = tk.StringVar(value="gemini")
        ttk.Combobox(r1, textvariable=self.engine_var, width=15, state="readonly", values=["gemini", "chatgpt"]).pack(side="left", padx=3)

        self.export_only_var = tk.BooleanVar(value=False)
        tk.Checkbutton(r1, text="⚠️ Chỉ xuất Excel", variable=self.export_only_var, bg="#f5f5f5", fg="#d35400", font=("Segoe UI", 9, "bold")).pack(side="left", padx=20)

        r2 = tk.Frame(f_cfg, bg="#f5f5f5"); r2.pack(fill="x", padx=5, pady=3)
        tk.Label(r2, text="Lưu tại:", bg="#f5f5f5", font=("Segoe UI", 9), width=8, anchor="w").pack(side="left")
        self.outdir_var = tk.StringVar()
        tk.Entry(r2, textvariable=self.outdir_var, width=45).pack(side="left", padx=3)
        tk.Button(r2, text="Chọn...", command=self.select_outdir, bg="#16a085", fg="white", relief="flat").pack(side="left")

        f_list = tk.LabelFrame(self.root, text=" Kết quả ", bg="#f5f5f5", font=("Segoe UI", 9, "bold"))
        f_list.pack(fill="both", expand=True, padx=10, pady=3)
        cols = ("STT", "File gốc", "Nội dung OCR", "Mã ghép / Cảnh báo")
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

    def setup_api_keys(self):
        win = tk.Toplevel(self.root)
        win.title("Hướng dẫn cài đặt API Key")
        win.geometry("600x450")
        win.configure(bg="white")
        config = get_saved_config()
        
        tk.Label(win, text="HƯỚNG DẪN LẤY API KEY", font=("Segoe UI", 14, "bold"), bg="white", fg="#2c3e50").pack(pady=10)
        
        f_gemini = tk.LabelFrame(win, text=" 1. Google Gemini (Miễn phí) ", bg="white", font=("Segoe UI", 10, "bold"), fg="#27ae60")
        f_gemini.pack(fill="x", padx=20, pady=10)
        tk.Label(f_gemini, text="Bước 1: Bấm nút bên dưới -> Đăng nhập Google.\nBước 2: Bấm 'Create API key'.\nBước 3: Copy mã 'AIza...' dán vào ô dưới.", justify="left", bg="white", font=("Segoe UI", 10)).pack(anchor="w", padx=10, pady=5)
        tk.Button(f_gemini, text="🌐 Mở trang Google AI Studio", command=lambda: webbrowser.open("https://aistudio.google.com/app/apikey"), bg="#DB4437", fg="white", relief="flat").pack(anchor="w", padx=10, pady=5)
        gemini_entry = tk.Entry(f_gemini, width=55, font=("Consolas", 10))
        gemini_entry.pack(padx=10, pady=5)
        if config.get("gemini_key"): gemini_entry.insert(0, config["gemini_key"])

        f_gpt = tk.LabelFrame(win, text=" 2. OpenAI ChatGPT (Trả phí) ", bg="white", font=("Segoe UI", 10, "bold"), fg="#e67e22")
        f_gpt.pack(fill="x", padx=20, pady=10)
        tk.Label(f_gpt, text="Bước 1: Bấm nút bên dưới -> Đăng nhập.\nBước 2: Bấm 'Create new secret key'.\nBước 3: Copy mã 'sk-...' dán vào ô dưới.", justify="left", bg="white", font=("Segoe UI", 10)).pack(anchor="w", padx=10, pady=5)
        tk.Button(f_gpt, text="🌐 Mở trang OpenAI Platform", command=lambda: webbrowser.open("https://platform.openai.com/api-keys"), bg="#10a37f", fg="white", relief="flat").pack(anchor="w", padx=10, pady=5)
        gpt_entry = tk.Entry(f_gpt, width=55, font=("Consolas", 10))
        gpt_entry.pack(padx=10, pady=5)
        if config.get("openai_key"): gpt_entry.insert(0, config["openai_key"])

        def save_keys():
            save_config({"gemini_key": gemini_entry.get().strip(), "openai_key": gpt_entry.get().strip()})
            messagebox.showinfo("OK", "Đã lưu!", parent=win)
            win.destroy()

        tk.Button(win, text="💾 LƯU API KEY", command=save_keys, bg="#27ae60", fg="white", font=("Segoe UI", 11, "bold"), width=20, relief="flat").pack(pady=10)

    def select_files(self):
        files = filedialog.askopenfilenames(title="Chọn ảnh", filetypes=[("Images", " ".join(f"*{e}" for e in SUPPORTED_EXT))])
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
            messagebox.showwarning("Lỗi", "Vui lòng nhập tiền tố."); return

        engine = self.engine_var.get()
        config = get_saved_config()
        if engine == "gemini" and not config.get("gemini_key"):
            messagebox.showwarning("Lỗi", "Chưa có Gemini API Key."); return
        if engine == "chatgpt" and not config.get("openai_key"):
            messagebox.showwarning("Lỗi", "Chưa có ChatGPT API Key."); return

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
        
        threading.Thread(target=self._process_worker, args=(outdir, vin_p, eng_p, is_export_only, engine, config), daemon=True).start()

    def stop_processing(self):
        self._stop_flag = True

    def _process_worker(self, outdir, vin_p, eng_p, is_export_only, engine, config):
        total = len(self.image_paths)
        for idx, path in enumerate(self.image_paths):
            if self._stop_flag: break
            fname = os.path.basename(path)
            self.root.after(0, lambda i=idx, f=fname: self.status.config(text=f"Đang xử lý ({i+1}/{total}): {f}"))
            
            ai_error = None
            try:
                if engine == "gemini": raw_text, ai_error = OCREngines.gemini(path, config["gemini_key"])
                elif engine == "chatgpt": raw_text, ai_error = OCREngines.chatgpt(path, config["openai_key"])
            except Exception as e:
                raw_text = ""; ai_error = f"LỖI HỆ THỐNG: {str(e)[:50]}"
                
            if ai_error:
                self.results.append({"old_name": fname, "new_name": "unknown", "full_code": "", "raw_text": "", "warning": ai_error})
                self.root.after(0, lambda i=idx, r=self.results[-1]: self._update_row(i, r))
                self.root.after(0, lambda v=idx+1: self.progress.configure(value=v))
                continue
                
            vin_full, vin_suffix, vin_msg = extract_and_verify(raw_text, vin_p, is_vin=True) if vin_p else ("", "", "")
            eng_full, eng_suffix, eng_msg = extract_and_verify(raw_text, eng_p, is_vin=False) if eng_p else ("", "", "")

            final_name, final_code, warning_msg = "unknown", "", "OK"
            
            if vin_full:
                final_code, final_name, warning_msg = vin_full, f"K_{vin_suffix}", vin_msg
            elif eng_full:
                final_code, final_name, warning_msg = eng_full, f"M_{eng_suffix}", eng_msg
            else:
                warning_msg = f"Lỗi: {vin_msg if vin_msg else eng_msg}"

            ext = os.path.splitext(path)[1].lower() or ".jpg"
            new_path = path
            if not is_export_only and final_name != "unknown":
                try:
                    dest = unique_path(outdir, final_name, ext)
                    shutil.copy2(path, dest)
                    new_path = dest
                except Exception: pass
                
            self.results.append({
                "old_name": fname, "new_path": new_path, "new_name": final_name, 
                "full_code": final_code, "raw_text": raw_text, "warning": warning_msg
            })
            self.root.after(0, lambda i=idx, r=self.results[-1]: self._update_row(i, r))
            self.root.after(0, lambda v=idx+1: self.progress.configure(value=v))
        self.root.after(0, self._done)

    def _update_row(self, idx, result):
        children = self.tree.get_children()
        if idx < len(children):
            display = f"{result['full_code']} - {result['warning']}"
            self.tree.item(children[idx], values=(idx + 1, result["old_name"], (result["raw_text"][:80] or "").replace("\n", " "), display))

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
        headers = ["STT", "Tên file gốc", "Mã đã ghép", "CẢNH BÁO", "Nội dung OCR", "Thời gian"]
        ws.append(headers)
        
        fill = PatternFill("solid", fgColor="3498DB")
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF"); cell.fill = fill
            
        for i, r in enumerate(self.results, 1):
            ws.append([i, r["old_name"], r["full_code"], r["warning"], r["raw_text"], datetime.now().strftime("%H:%M:%S")])
            status_cell = ws.cell(row=i+1, column=4)
            if "Lỗi" in r["warning"] or "CẢNH BÁO" in r["warning"]:
                status_cell.font = Font(color="E74C3C", bold=True)
            else:
                status_cell.font = Font(color="27AE60", bold=True)
            
        ws.column_dimensions['A'].width = 6; ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 30; ws.column_dimensions['D'].width = 35
        ws.column_dimensions['E'].width = 50; ws.freeze_panes = "A2"
        
        try:
            wb.save(save_path)
            messagebox.showinfo("OK", "Đã xuất Excel thành công!")
        except Exception as e:
            messagebox.showerror("Lỗi", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = OCRApp(root)
    root.mainloop()
