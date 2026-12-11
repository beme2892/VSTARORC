"""
VSTARORC — OCR Đổi tên ảnh & Xuất Excel
Tác giả: VSTARORC
Giấy phép: MIT
"""
import os
import re
import sys
import shutil
import tempfile
import threading
import traceback
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pytesseract
from PIL import Image, ImageTk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import pyperclip

# ============ ĐƯỜNG DẪN TÀI NGUYÊN (chạy .py và .exe) ============
def resource_path(relative):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative)
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)

# Cấu hình Tesseract: ưu tiên bản portable đi kèm, sau đó tới hệ thống
_tess_candidates = [
    resource_path(os.path.join("tesseract_portable", "tesseract.exe")),
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
]
for _p in _tess_candidates:
    if os.path.exists(_p):
        pytesseract.pytesseract.tesseract_cmd = _p
        break

_tessdata = resource_path("tessdata")
if os.path.isdir(_tessdata):
    os.environ["TESSDATA_PREFIX"] = _tessdata

SUPPORTED_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".gif")


# ============================================================
# ENGINE OCR
# ============================================================
class OCREngines:
    _easyocr_reader = None
    _paddleocr_reader = None
    _gemini_configured = False

    @classmethod
    def tesseract(cls, img_path, lang="vie+eng"):
        img = Image.open(img_path)
        return pytesseract.image_to_string(img, lang=lang).strip()

    @classmethod
    def easyocr(cls, img_path, lang="vie+eng"):
        try:
            import easyocr
        except ImportError:
            raise RuntimeError("Chưa cài easyocr. Chạy: pip install easyocr")
        if cls._easyocr_reader is None:
            langs = ["vi", "en"] if "vie" in lang else ["en"]
            cls._easyocr_reader = easyocr.Reader(langs, gpu=False)
        result = cls._easyocr_reader.readtext(img_path, detail=0, paragraph=True)
        return "\n".join(result).strip()

    @classmethod
    def paddleocr(cls, img_path, lang="vie+eng"):
        try:
            from paddleocr import PaddleOCR
        except ImportError:
            raise RuntimeError("Chưa cài paddleocr. Chạy: pip install paddleocr paddlepaddle")
        if cls._paddleocr_reader is None:
            paddle_lang = "vi" if "vie" in lang else "en"
            try:
                cls._paddleocr_reader = PaddleOCR(lang=paddle_lang, use_angle_cls=True, show_log=False)
            except TypeError:
                cls._paddleocr_reader = PaddleOCR(lang=paddle_lang, use_angle_cls=True)
        result = cls._paddleocr_reader.ocr(img_path, cls=True)
        lines = []
        if result and result[0]:
            for item in result[0]:
                lines.append(item[1][0])
        return "\n".join(lines).strip()

    @classmethod
    def gemini(cls, img_path, lang="vie+eng"):
        try:
            import google.generativeai as genai
        except ImportError:
            raise RuntimeError("Chưa cài google-generativeai. Chạy: pip install google-generativeai")
        api_key = os.getenv("GEMINI_API_KEY", "").strip()
        if not api_key:
            raise RuntimeError(
                "Chưa có GEMINI_API_KEY.\n"
                "Windows: set GEMINI_API_KEY=your_key\n"
                "Mac/Linux: export GEMINI_API_KEY=your_key"
            )
        if not cls._gemini_configured:
            genai.configure(api_key=api_key)
            cls._gemini_configured = True
        model = genai.GenerativeModel("gemini-1.5-flash")
        img = Image.open(img_path)
        prompt = ("Trích xuất toàn bộ văn bản trong ảnh. Chỉ trả về văn bản thuần, "
                  "không mô tả, không markdown. Giữ nguyên ngôn ngữ gốc và xuống dòng hợp lý.")
        response = model.generate_content([prompt, img])
        return (response.text or "").strip()


ENGINE_MAP = {
    "tesseract": OCREngines.tesseract,
    "easyocr": OCREngines.easyocr,
    "paddleocr": OCREngines.paddleocr,
    "gemini": OCREngines.gemini,
}


# ============================================================
# CHỤP MÀN HÌNH
# ============================================================
class ScreenshotSelector:
    def __init__(self, master, on_done):
        import mss
        self.on_done = on_done
        self.start_x = self.start_y = None
        self.rect = None
        with mss.mss() as sct:
            monitor = sct.monitors[0]
            raw = sct.grab(monitor)
            self.screenshot = Image.frombytes("RGB", raw.size, raw.rgb)
        self.top = tk.Toplevel(master)
        self.top.attributes("-fullscreen", True)
        self.top.attributes("-topmost", True)
        self.top.configure(cursor="cross", bg="black")
        sw, sh = self.top.winfo_screenwidth(), self.top.winfo_screenheight()
        self.bg_photo = ImageTk.PhotoImage(self.screenshot.resize((sw, sh)))
        self.canvas = tk.Canvas(self.top, width=sw, height=sh, highlightthickness=0, cursor="cross")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.create_image(0, 0, image=self.bg_photo, anchor="nw")
        self.canvas.create_rectangle(0, 0, sw, sh, fill="black", stipple="gray50")
        self.canvas.create_text(sw // 2, 30, text="🖱️ Kéo chọn vùng OCR  •  ESC để hủy",
                                fill="white", font=("Segoe UI", 14, "bold"))
        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.top.bind("<Escape>", lambda e: self.cancel())
        self.top.focus_force()

    def on_press(self, e):
        self.start_x, self.start_y = e.x, e.y
        if self.rect:
            self.canvas.delete(self.rect)
        self.rect = self.canvas.create_rectangle(e.x, e.y, e.x, e.y, outline="#00ff88", width=3)

    def on_drag(self, e):
        if self.rect:
            self.canvas.coords(self.rect, self.start_x, self.start_y, e.x, e.y)

    def on_release(self, e):
        x1, y1, x2, y2 = self.start_x, self.start_y, e.x, e.y
        left, top = min(x1, x2), min(y1, y2)
        right, bottom = max(x1, x2), max(y1, y2)
        if right - left < 5 or bottom - top < 5:
            self.cancel()
            return
        sw = self.top.winfo_screenwidth()
        sh = self.top.winfo_screenheight()
        iw, ih = self.screenshot.size
        sx, sy = iw / sw, ih / sh
        cropped = self.screenshot.crop((int(left * sx), int(top * sy), int(right * sx), int(bottom * sy)))
        self.top.destroy()
        self.on_done(cropped)

    def cancel(self):
        self.top.destroy()
        self.on_done(None)


# ============================================================
# TIỆN ÍCH
# ============================================================
def clean_filename(text, max_len=80):
    if not text:
        return "unknown"
    text = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return (text[:max_len].strip() or "unknown")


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


# ============================================================
# ỨNG DỤNG CHÍNH
# ============================================================
class OCRApp:
    def __init__(self, root):
        self.root = root
        root.title("VSTARORC — OCR Đổi tên ảnh & Xuất Excel")
        root.geometry("900x780")
        root.configure(bg="#f5f5f5")
        self.image_paths = []
        self.results = []
        self.last_snip_path = None
        self._stop_flag = False
        self._build_ui()

    def _build_ui(self):
        tk.Label(self.root, text="📷 VSTARORC — OCR Đổi tên ảnh & Xuất Excel",
                 font=("Segoe UI", 16, "bold"), bg="#f5f5f5", fg="#2c3e50").pack(pady=8)

        # Chụp màn hình
        f_snip = tk.LabelFrame(self.root, text=" ✂️ Chụp màn hình → OCR → Copy ",
                               bg="#f5f5f5", font=("Segoe UI", 10, "bold"))
        f_snip.pack(fill="x", padx=15, pady=6)
        row = tk.Frame(f_snip, bg="#f5f5f5")
        row.pack(fill="x", padx=8, pady=6)
        tk.Button(row, text="✂️ Chụp vùng", command=self.capture_screen,
                  bg="#e67e22", fg="white", font=("Segoe UI", 10, "bold"),
                  width=14, height=2, relief="flat").pack(side="left", padx=4)
        tk.Button(row, text="🤖 Chụp + AI", command=self.capture_with_ai,
                  bg="#2980b9", fg="white", font=("Segoe UI", 10, "bold"),
                  width=14, height=2, relief="flat").pack(side="left", padx=4)
        tk.Button(row, text="📋 Copy lại", command=self.copy_last,
                  bg="#34495e", fg="white", font=("Segoe UI", 10, "bold"),
                  width=12, height=2, relief="flat").pack(side="left", padx=4)
        tk.Button(row, text="➕ Thêm vào DS", command=self.add_snip_to_list,
                  bg="#8e44ad", fg="white", font=("Segoe UI", 10, "bold"),
                  width=14, height=2, relief="flat").pack(side="left", padx=4)
        self.snip_text = tk.Text(f_snip, height=4, font=("Consolas", 10), wrap="word",
                                 bg="#fffef7", relief="solid", bd=1)
        self.snip_text.pack(fill="x", padx=8, pady=(0, 8))
        self.snip_text.insert("1.0", "(Nội dung OCR vùng chụp sẽ hiện ở đây — có thể sửa trước khi copy)")
        self.snip_text.config(fg="#888")

        # Thêm ảnh / thư mục
        f_add = tk.Frame(self.root, bg="#f5f5f5")
        f_add.pack(pady=5)
        for txt, cmd, color in [
            ("📁 Thêm ảnh", self.select_files, "#3498db"),
            ("📂 Thêm thư mục (đệ quy)", self.select_folder_recursive, "#9b59b6"),
            ("📂 Thêm thư mục (1 cấp)", self.select_folder_flat, "#8e44ad"),
            ("🗑️ Xóa danh sách", self.clear_list, "#e74c3c"),
        ]:
            tk.Button(f_add, text=txt, command=cmd, bg=color, fg="white",
                      font=("Segoe UI", 9, "bold"), width=18, height=2,
                      relief="flat").pack(side="left", padx=3)

        # Cấu hình
        f_cfg = tk.LabelFrame(self.root, text=" Cấu hình ",
                              bg="#f5f5f5", font=("Segoe UI", 10, "bold"))
        f_cfg.pack(fill="x", padx=15, pady=6)
        r1 = tk.Frame(f_cfg, bg="#f5f5f5"); r1.pack(fill="x", padx=10, pady=4)
        tk.Label(r1, text="Engine OCR:", bg="#f5f5f5", font=("Segoe UI", 10),
                 width=12, anchor="w").pack(side="left")
        self.engine_var = tk.StringVar(value="tesseract")
        ttk.Combobox(r1, textvariable=self.engine_var, width=15, state="readonly",
                     values=["tesseract", "easyocr", "paddleocr", "gemini"]).pack(side="left", padx=4)
        tk.Label(r1, text="Ngôn ngữ:", bg="#f5f5f5",
                 font=("Segoe UI", 10)).pack(side="left", padx=(15, 4))
        self.lang_var = tk.StringVar(value="vie+eng")
        ttk.Combobox(r1, textvariable=self.lang_var, width=12, state="readonly",
                     values=["vie+eng", "vie", "eng", "jpn", "chi_sim"]).pack(side="left")

        r2 = tk.Frame(f_cfg, bg="#f5f5f5"); r2.pack(fill="x", padx=10, pady=4)
        tk.Label(r2, text="Lưu ảnh đổi tên tại:", bg="#f5f5f5",
                 font=("Segoe UI", 10), width=18, anchor="w").pack(side="left")
        self.outdir_var = tk.StringVar()
        tk.Entry(r2, textvariable=self.outdir_var, width=45).pack(side="left", padx=4)
        tk.Button(r2, text="Chọn...", command=self.select_outdir,
                  bg="#16a085", fg="white", relief="flat").pack(side="left")

        r3 = tk.Frame(f_cfg, bg="#f5f5f5"); r3.pack(fill="x", padx=10, pady=4)
        self.mode_var = tk.StringVar(value="copy")
        tk.Label(r3, text="Chế độ:", bg="#f5f5f5", font=("Segoe UI", 10),
                 width=12, anchor="w").pack(side="left")
        tk.Radiobutton(r3, text="Copy (giữ gốc)", variable=self.mode_var,
                       value="copy", bg="#f5f5f5").pack(side="left", padx=4)
        tk.Radiobutton(r3, text="Move (di chuyển)", variable=self.mode_var,
                       value="move", bg="#f5f5f5").pack(side="left", padx=4)
        tk.Radiobutton(r3, text="Chỉ đổi tên tại chỗ", variable=self.mode_var,
                       value="rename_only", bg="#f5f5f5").pack(side="left", padx=4)

        # Danh sách
        f_list = tk.LabelFrame(self.root, text=" Danh sách ảnh cần xử lý ",
                               bg="#f5f5f5", font=("Segoe UI", 10, "bold"))
        f_list.pack(fill="both", expand=True, padx=15, pady=5)
        cols = ("STT", "File gốc", "Nội dung OCR", "Tên mới")
        self.tree = ttk.Treeview(f_list, columns=cols, show="headings", height=9)
        for c, w in zip(cols, (50, 220, 380, 220)):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, anchor="w")
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(f_list, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)

        # Hành động
        f_act = tk.Frame(self.root, bg="#f5f5f5")
        f_act.pack(fill="x", padx=15, pady=8)
        self.progress = ttk.Progressbar(f_act, mode="determinate")
        self.progress.pack(fill="x", pady=4)
        self.status = tk.Label(f_act, text="Sẵn sàng", bg="#f5f5f5",
                               fg="#7f8c8d", font=("Segoe UI", 9))
        self.status.pack()
        btn_row = tk.Frame(f_act, bg="#f5f5f5"); btn_row.pack(pady=6)
        self.btn_run = tk.Button(btn_row, text="▶ BẮT ĐẦU XỬ LÝ",
                                 command=self.start_processing, bg="#27ae60",
                                 fg="white", font=("Segoe UI", 12, "bold"),
                                 width=18, height=2, relief="flat")
        self.btn_run.pack(side="left", padx=4)
        self.btn_stop = tk.Button(btn_row, text="⏹ Dừng",
                                  command=self.stop_processing, bg="#c0392b",
                                  fg="white", font=("Segoe UI", 12, "bold"),
                                  width=10, height=2, relief="flat", state="disabled")
        self.btn_stop.pack(side="left", padx=4)
        self.btn_export = tk.Button(btn_row, text="📊 Xuất Excel",
                                    command=self.export_excel, bg="#f39c12",
                                    fg="white", font=("Segoe UI", 12, "bold"),
                                    width=14, height=2, relief="flat", state="disabled")
        self.btn_export.pack(side="left", padx=4)

    # === Thêm ảnh / thư mục ===
    def select_files(self):
        files = filedialog.askopenfilenames(
            title="Chọn ảnh",
            filetypes=[("Image files", " ".join(f"*{e}" for e in SUPPORTED_EXT))])
        added = 0
        for f in files:
            if f not in self.image_paths:
                self.image_paths.append(f); added += 1
        if added:
            self.refresh_tree()
            self.status.config(text=f"Đã thêm {added} ảnh. Tổng: {len(self.image_paths)}")

    def select_folder_recursive(self):
        folder = filedialog.askdirectory(title="Chọn thư mục (quét cả thư mục con)")
        if folder: self._add_folder(folder, recursive=True)

    def select_folder_flat(self):
        folder = filedialog.askdirectory(title="Chọn thư mục (chỉ 1 cấp)")
        if folder: self._add_folder(folder, recursive=False)

    def _add_folder(self, folder, recursive):
        found = scan_folder(folder, recursive=recursive)
        added = 0
        for f in found:
            if f not in self.image_paths:
                self.image_paths.append(f); added += 1
        self.refresh_tree()
        scope = "đệ quy" if recursive else "1 cấp"
        self.status.config(text=f"Quét {scope}: tìm {len(found)} ảnh, thêm mới {added}. "
                                f"Tổng DS: {len(self.image_paths)}")
        if not found:
            messagebox.showinfo("Không có ảnh", f"Không tìm thấy ảnh nào trong:\n{folder}")

    def clear_list(self):
        self.image_paths.clear(); self.results.clear()
        self.refresh_tree()
        self.btn_export.config(state="disabled")
        self.status.config(text="Đã xóa danh sách.")

    def select_outdir(self):
        d = filedialog.askdirectory(title="Chọn thư mục lưu ảnh đổi tên")
        if d: self.outdir_var.set(d)

    def refresh_tree(self):
        for i in self.tree.get_children(): self.tree.delete(i)
        for idx, p in enumerate(self.image_paths, 1):
            self.tree.insert("", "end", values=(idx, os.path.basename(p), "", ""))

    # === Chụp màn hình ===
    def capture_screen(self):
        self.root.withdraw()
        self.root.after(200, lambda: ScreenshotSelector(self.root, self._on_snip_done))

    def capture_with_ai(self):
        if not os.getenv("GEMINI_API_KEY"):
            messagebox.showwarning("Thiếu API Key",
                "Cần đặt biến môi trường GEMINI_API_KEY.\n\n"
                "Windows (PowerShell): $env:GEMINI_API_KEY='your_key'\n"
                "Mac/Linux: export GEMINI_API_KEY='your_key'")
            return
        prev = self.engine_var.get(); self.engine_var.set("gemini")
        self.root.withdraw()
        self.root.after(200, lambda: ScreenshotSelector(self.root,
                          lambda img: self._on_snip_done(img, restore_engine=prev)))

    def _on_snip_done(self, cropped_img, restore_engine=None):
        self.root.deiconify()
        if cropped_img is None:
            if restore_engine: self.engine_var.set(restore_engine)
            return
        tmp = os.path.join(tempfile.gettempdir(),
            f"snip_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
        cropped_img.save(tmp); self.last_snip_path = tmp
        self.status.config(text="Đang OCR vùng chụp...")
        threading.Thread(target=self._ocr_snip_worker,
                         args=(tmp, restore_engine), daemon=True).start()

    def _ocr_snip_worker(self, img_path, restore_engine):
        engine = self.engine_var.get(); err = None
        try:
            text = ENGINE_MAP[engine](img_path, self.lang_var.get())
        except Exception as e:
            text = ""; err = str(e); traceback.print_exc()

        def ui():
            if restore_engine: self.engine_var.set(restore_engine)
            self.snip_text.config(fg="black")
            self.snip_text.delete("1.0", "end")
            self.snip_text.insert("1.0", text or (f"[LỖI] {err}" if err else "(Không đọc được)"))
            if text:
                try:
                    pyperclip.copy(text)
                    self.status.config(text=f"✅ OCR [{engine}] thành công, đã copy clipboard!")
                except Exception as e:
                    self.status.config(text=f"OCR xong nhưng không copy được: {e}")
            else:
                self.status.config(text=f"⚠️ OCR [{engine}] không đọc được nội dung.")
                if err: messagebox.showerror("Lỗi engine", err)
        self.root.after(0, ui)

    def copy_last(self):
        text = self.snip_text.get("1.0", "end").strip()
        if not text or text.startswith("("):
            messagebox.showwarning("Cảnh báo", "Không có nội dung để copy!"); return
        pyperclip.copy(text)
        self.status.config(text="✅ Đã copy vào clipboard!")

    def add_snip_to_list(self):
        if not self.last_snip_path or not os.path.exists(self.last_snip_path):
            messagebox.showwarning("Cảnh báo", "Chưa có ảnh chụp nào. Hãy chụp trước!"); return
        if self.last_snip_path not in self.image_paths:
            self.image_paths.append(self.last_snip_path); self.refresh_tree()
            self.status.config(text="Đã thêm ảnh chụp vào danh sách.")

    # === Xử lý hàng loạt ===
    def start_processing(self):
        if not self.image_paths:
            messagebox.showwarning("Cảnh báo", "Chưa có ảnh nào!"); return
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
        self.status.config(text="Đang dừng sau ảnh hiện tại...")

    def _process_worker(self, outdir):
        engine = self.engine_var.get()
        lang = self.lang_var.get()
        mode = self.mode_var.get()
        total = len(self.image_paths)
        error_count = 0
        for idx, path in enumerate(self.image_paths):
            if self._stop_flag: break
            fname = os.path.basename(path)
            self.root.after(0, lambda i=idx, f=fname: self.status.config(
                text=f"Đang xử lý ({i+1}/{total}): {f}  [engine: {engine}]"))
            try:
                text = ENGINE_MAP[engine](path, lang)
            except Exception as e:
                text = ""; error_count += 1
                print(f"Lỗi OCR {fname}: {e}")
            new_name = clean_filename(text)
            ext = os.path.splitext(path)[1].lower() or ".png"
            try:
                if mode == "rename_only":
                    dest = unique_path(os.path.dirname(path), new_name, ext)
                    if dest != path: os.rename(path, dest)
                else:
                    dest = unique_path(outdir, new_name, ext)
                    if mode == "move": shutil.move(path, dest)
                    else: shutil.copy2(path, dest)
            except Exception as e:
                print(f"Lỗi di chuyển/đổi tên {path}: {e}"); dest = path
            self.results.append({
                "old_name": fname, "old_path": path,
                "new_name": os.path.basename(dest), "new_path": dest,
                "text": text, "engine": engine,
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            self.root.after(0, lambda i=idx, r=self.results[-1]: self._update_row(i, r))
            self.root.after(0, lambda v=idx+1: self.progress.configure(value=v))
        self.root.after(0, lambda: self._done(engine, error_count))

    def _update_row(self, idx, result):
        children = self.tree.get_children()
        if idx < len(children):
            self.tree.item(children[idx], values=(
                idx + 1, result["old_name"],
                (result["text"][:180] or "(trống)").replace("\n", " "),
                result["new_name"]))

    def _done(self, engine, error_count):
        stopped = self._stop_flag
        self.btn_run.config(state="normal")
        self.btn_stop.config(state="disabled")
        if self.results: self.btn_export.config(state="normal")
        msg = f"{'⏹ Dừng' if stopped else '✅ Hoàn tất'}: {len(self.results)}/{len(self.image_paths)} ảnh"
        if error_count: msg += f" | {error_count} lỗi OCR"
        self.status.config(text=msg)
        if self.results: messagebox.showinfo("Kết quả", msg + f"\nEngine: {engine}")
        else: messagebox.showwarning("Không có kết quả", "Không ảnh nào được xử lý.")

    # === Xuất Excel ===
    def export_excel(self):
        if not self.results:
            messagebox.showwarning("Cảnh báo", "Chưa có dữ liệu!"); return
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"vstarorc_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        if not save_path: return
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Ket qua OCR"
        headers = ["STT", "Tên file gốc", "Tên file mới", "Nội dung OCR",
                   "Engine", "Đường dẫn mới", "Thời gian"]
        ws.append(headers)
        fill = PatternFill("solid", fgColor="3498DB")
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF", size=11)
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for i, r in enumerate(self.results, 1):
            ws.append([i, r["old_name"], r["new_name"], r["text"],
                       r["engine"], r["new_path"], r["time"]])
        widths = [6, 30, 30, 60, 12, 50, 20]
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
        for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "A2"
        try:
            wb.save(save_path)
            messagebox.showinfo("Thành công", f"Đã xuất Excel:\n{save_path}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không lưu được:\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = OCRApp(root)
    root.mainloop()