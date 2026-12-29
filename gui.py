# PaddleOCR table -> Excel, minimal desktop UI (Tkinter, no extra deps)
# Modes: PP-StructureV3 (printed tables, direct xlsx) / PaddleOCR-VL
# (handwritten tables, markdown -> parsed to xlsx)
import os, re, sys, threading, traceback
from datetime import date
from html.parser import HTMLParser
from pathlib import Path

BASE = Path(__file__).resolve().parent
# pythonw.exe has no console: sys.stdout/stderr are None, and paddlex's
# download progress writer crashes on sys.stderr.write. Redirect to a log.
if sys.stdout is None or sys.stderr is None:
    _log = open(BASE / "gui.log", "a", encoding="utf-8", buffering=1)
    sys.stdout = sys.stdout or _log
    sys.stderr = sys.stderr or _log
os.environ.setdefault("PADDLE_PDX_CACHE_HOME", str(BASE / "models"))
os.environ.setdefault("HF_HOME", str(BASE / "models" / "hf"))
os.environ.setdefault("PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK", "True")

# Paddle spawns helper subprocesses (nvidia-smi/git/...) that flash a
# console window; force CREATE_NO_WINDOW on every Popen.
if sys.platform == "win32":
    import subprocess
    _orig_popen = subprocess.Popen
    class _NoWindowPopen(_orig_popen):
        def __init__(self, *a, **kw):
            kw["creationflags"] = kw.get("creationflags", 0) | 0x08000000
            super().__init__(*a, **kw)
    subprocess.Popen = _NoWindowPopen

import tkinter as tk
from tkinter import filedialog, messagebox, ttk


class _TableParser(HTMLParser):
    """Collect <table> rows from HTML embedded in VL markdown output."""
    def __init__(self):
        super().__init__()
        self.tables, self._t, self._r, self._c = [], None, None, None

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self._t = []
        elif tag == "tr" and self._t is not None:
            self._r = []
        elif tag in ("td", "th") and self._r is not None:
            self._c = ""

    def handle_data(self, data):
        if self._c is not None:
            self._c += data

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self._c is not None:
            self._r.append(self._c.strip()); self._c = None
        elif tag == "tr" and self._r is not None:
            if self._r:
                self._t.append(self._r)
            self._r = None
        elif tag == "table" and self._t is not None:
            if self._t:
                self.tables.append(self._t)
            self._t = None


def md_tables(text):
    """Extract tables (list of row lists) from markdown + embedded HTML."""
    tables = []
    p = _TableParser(); p.feed(text); tables += p.tables
    rows = []
    for line in text.splitlines():
        line = line.strip()
        if line.startswith("|") and line.endswith("|"):
            cells = [c.strip() for c in line.strip("|").split("|")]
            if all(re.fullmatch(r":?-{2,}:?", c or "-") for c in cells):
                continue  # separator row
            rows.append(cells)
        elif rows:
            tables.append(rows); rows = []
    if rows:
        tables.append(rows)
    return [t for t in tables if len(t) >= 1 and any(any(c for c in r) for r in t)]


def _autofit(ws):
    from openpyxl.utils import get_column_letter
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            text = str(cell.value)
            w = sum(2 if ord(ch) > 127 else 1 for ch in text) + 2
            widths[cell.column] = max(widths.get(cell.column, 8), min(w, 40))
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def _cell_value(c):
    """Numeric value of a cell (int/float or =a+b formula), else None."""
    if isinstance(c, (int, float)):
        return float(c)
    if isinstance(c, str) and c.startswith("=") and re.fullmatch(r"\d+(\+\d+)+", c[1:]):
        return float(sum(int(x) for x in c[1:].split("+")))
    return None


def _add_calc_columns(ws):
    """Insert a header row and append 总数 (sum of the 3 numeric columns)
    and 良品率 (first / 总数) columns."""
    from openpyxl.utils import get_column_letter
    max_col = ws.max_column
    total_col, ratio_col = max_col + 1, max_col + 2
    ws.insert_rows(1)
    from openpyxl.styles import Alignment
    for col, name in ((total_col, "总数"), (ratio_col, "良品率")):
        cell = ws.cell(1, col)
        cell.value = name
        cell.alignment = Alignment(horizontal="center")
    for r in range(2, ws.max_row + 1):
        nums = [(c, _cell_value(ws.cell(r, c).value))
                for c in range(1, max_col + 1)]
        nums = [(c, v) for c, v in nums if v is not None]
        if len(nums) < 2:
            continue
        cols = [c for c, _ in nums[:3]]
        rng = "+".join(f"{get_column_letter(c)}{r}" for c in cols)
        ws.cell(r, total_col).value = f"={rng}"
        ratio_cell = ws.cell(r, ratio_col)
        ratio_cell.value = f"={get_column_letter(cols[0])}{r}/{get_column_letter(total_col)}{r}"
        ratio_cell.number_format = "0.00%"


def tables_to_xlsx(tables, target):
    from openpyxl import Workbook
    wb = Workbook(); wb.remove(wb.active)
    for n, t in enumerate(tables, 1):
        # drop the checkmark column (mostly ✓/✔ cells)
        width = max((len(r) for r in t), default=0)
        drop = set()
        for c in range(width):
            cells = [r[c].strip() for r in t if c < len(r) and isinstance(r[c], str) and r[c].strip()]
            if cells and sum(v in ("✓", "✔", "√") for v in cells) >= max(1, len(cells) // 2):
                drop.add(c)
        t = [[v for c, v in enumerate(r) if c not in drop] for r in t]
        ws = wb.create_sheet(f"表{n}")
        for row in t:
            ws.append([_num(c) for c in row])
        _add_calc_columns(ws)
        _autofit(ws)
    wb.save(target)


def _num(c):
    if isinstance(c, str):
        if re.fullmatch(r"-?\d+(\.\d+)?", c):
            return float(c) if "." in c else int(c)
        if re.fullmatch(r"\d+(\+\d+)+", c):
            return "=" + c  # 40+4 -> Excel formula, auto-sums
    return c


try:
    from tkinterdnd2 import TkinterDnD
    _Root = TkinterDnD.Tk
except Exception:
    _Root = tk.Tk


class App(_Root):
    def __init__(self):
        super().__init__()
        self.title("PaddleOCR 表格转 Excel - 胖子他 小/大 舅子的 姐姐/妹妹 专用")
        try:
            self.iconbitmap(str(BASE / "app.ico"))
        except Exception:
            pass
        w, h = 720, 480
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.pipelines = {}
        self.busy = False
        top = ttk.Frame(self, padding=12); top.pack(fill="x")
        self._gif_label = tk.Label(top)
        self._gif_label.pack(side="left", padx=(0, 8))
        self.after(50, self._animate_gif)
        self.btn = ttk.Button(top, text="选择表格图片 / PDF（可多选）", command=self.pick)
        self.btn.pack(side="left")
        self.open_btn = ttk.Button(top, text="打开输出文件夹", command=self.open_out, state="disabled")
        self.open_btn.pack(side="left", padx=8)
        cfg = {}
        try:
            import json
            cfg = json.loads((BASE / "config.json").read_text(encoding="utf-8"))
        except Exception:
            pass
        self.device_cfg = cfg.get("device")
        self.mode = tk.StringVar(value=cfg.get("mode", "vl"))
        ttk.Radiobutton(top, text="手写表 (VL)", variable=self.mode, value="vl").pack(side="left", padx=(16, 4))
        ttk.Radiobutton(top, text="打印表 (StructureV3)", variable=self.mode, value="v3").pack(side="left")
        self.status = ttk.Label(self, text="电脑准备卖命中", padding=(12, 0))
        self.status.pack(fill="x")
        self.log = tk.Text(self, height=20, wrap="word")
        self.log.pack(fill="both", expand=True, padx=12, pady=12)
        self.watermark = tk.Label(self.log, text="把图片拉到这里",
                                  font=("Microsoft YaHei", 28, "bold"), fg="#d9d9d9", bg="white")
        self.watermark.place(relx=0.5, rely=0.5, anchor="center")
        self.last_out = None
        self.after(100, self.enable_drop)

    def _animate_gif(self):
        gif = BASE / "app.gif"
        if not gif.exists():
            self._gif_label.destroy(); return
        frames = []
        i = 0
        while True:
            try:
                frames.append(tk.PhotoImage(file=str(gif), format=f"gif -index {i}").subsample(5, 5))
                i += 1
            except tk.TclError:
                break
        if not frames:
            self._gif_label.destroy(); return
        self._gif_frames = frames
        def tick(n=0):
            if self._gif_label.winfo_exists():
                self._gif_label.configure(image=frames[n % len(frames)])
                self.after(200, tick, n + 1)
        tick()

    def say(self, msg):
        def _show():
            if self.watermark.winfo_exists():
                self.watermark.destroy()
            self.log.insert("end", msg + "\n"); self.log.see("end")
        self.after(0, _show)

    def set_status(self, text):
        self.after(0, lambda: self.status.config(text=text))

    def start(self, files):
        if self.busy or not files:
            return
        self.busy = True; self.btn.config(state="disabled")
        self.status.config(text="电脑疯狂卖命中")
        threading.Thread(target=self.work, args=(list(files), self.mode.get()), daemon=True).start()

    def _dbg(self, msg):
        try:
            with open(BASE / "gui.log", "a", encoding="utf-8") as fh:
                fh.write("[drop] " + msg + "\n")
        except Exception:
            pass

    def enable_drop(self):
        # Preferred: tkinterdnd2 (proper OLE drag-and-drop).
        try:
            from tkinterdnd2 import DND_FILES
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
            self.log.drop_target_register(DND_FILES)
            self.log.dnd_bind("<<Drop>>", self._on_drop)
            self._dbg("tkinterdnd2 registered")
            return
        except Exception as e:
            self._dbg(f"tkinterdnd2 unavailable: {e!r}, falling back to WM_DROPFILES")
        self._enable_drop_win32()

    def _on_drop(self, event):
        files = list(self.tk.splitlist(event.data))
        exts = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff", ".pdf"}
        files = [f for f in files if Path(f).suffix.lower() in exts]
        self._dbg(f"drop event: {files}")
        if files:
            self.start(files)

    def _enable_drop_win32(self):
        # Windows native drag-and-drop (WM_DROPFILES), no extra packages.
        # Drops land on the child window under the cursor (the log Text),
        # so every widget window must accept files and be subclassed.
        if sys.platform != "win32":
            return
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32
        WM_DROPFILES = 0x0233
        GWLP_WNDPROC = -4
        WNDPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT,
                                     wintypes.WPARAM, wintypes.LPARAM)
        LONG_PTR = ctypes.c_ssize_t
        user32.SetWindowLongPtrW.restype = LONG_PTR
        user32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, LONG_PTR]
        user32.GetWindowLongPtrW.restype = LONG_PTR
        user32.GetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int]
        user32.CallWindowProcW.restype = LONG_PTR
        user32.CallWindowProcW.argtypes = [LONG_PTR, wintypes.HWND, wintypes.UINT,
                                           wintypes.WPARAM, wintypes.LPARAM]
        self._old_procs = {}

        def wndproc(h, msg, wp, lp):
            if msg == WM_DROPFILES:
                count = shell32.DragQueryFileW(wp, 0xFFFFFFFF, None, 0)
                files = []
                for i in range(count):
                    n = shell32.DragQueryFileW(wp, i, None, 0)
                    buf = ctypes.create_unicode_buffer(n + 1)
                    shell32.DragQueryFileW(wp, i, buf, n + 1)
                    files.append(buf.value)
                shell32.DragFinish(wp)
                exts = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff", ".pdf"}
                files = [f for f in files if Path(f).suffix.lower() in exts]
                if files:
                    self.after(0, lambda: self.start(files))
                return 0
            return user32.CallWindowProcW(self._old_procs[h], h, msg, wp, lp)

        self._wndproc = WNDPROC(wndproc)  # keep alive
        proc_ptr = ctypes.cast(self._wndproc, ctypes.c_void_p).value

        def hook(widget):
            hwnd = widget.winfo_id()
            shell32.DragAcceptFiles(hwnd, True)
            self._old_procs[hwnd] = user32.GetWindowLongPtrW(hwnd, GWLP_WNDPROC)
            user32.SetWindowLongPtrW(hwnd, GWLP_WNDPROC, proc_ptr)
            for child in widget.winfo_children():
                hook(child)

        self.update_idletasks()
        hook(self)
        self._dbg(f"WM_DROPFILES hooked {len(self._old_procs)} windows")
        # top-level frame window too
        root = user32.GetAncestor(self.winfo_id(), 2)
        if root and root not in self._old_procs:
            shell32.DragAcceptFiles(root, True)
            self._old_procs[root] = user32.GetWindowLongPtrW(root, GWLP_WNDPROC)
            user32.SetWindowLongPtrW(root, GWLP_WNDPROC, proc_ptr)

    def pick(self):
        if self.busy: return
        files = filedialog.askopenfilenames(
            title="选择表格图片",
            filetypes=[("图片/PDF", "*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff *.pdf"), ("所有文件", "*.*")])
        if files:
            self.start(list(files))

    def get_pipeline(self, mode):
        if mode not in self.pipelines:
            import paddle
            device = self.device_cfg or ("gpu:0" if paddle.device.is_compiled_with_cuda() and paddle.device.cuda.device_count() > 0 else "cpu")
            self.say(f"加载模型中（{mode}, {device}）…首次要下载模型，耐心等")
            if mode == "vl":
                from paddleocr import PaddleOCRVL
                self.pipelines[mode] = PaddleOCRVL(device=device)
            else:
                from paddleocr import PPStructureV3
                self.pipelines[mode] = PPStructureV3(
                    device=device, use_formula_recognition=False,
                    use_chart_recognition=False, use_seal_recognition=False)
        return self.pipelines[mode]

    def work(self, files, mode):
        try:
            pipe = self.get_pipeline(mode)
            for f in files:
                src = Path(f); out = src.parent / ("excel-" + date.today().isoformat()); out.mkdir(exist_ok=True)
                self.say(f"转换中：{src.name}")
                if mode == "vl":
                    tables = []
                    before = set(out.glob("*.md"))
                    for res in pipe.predict(str(src)):
                        res.save_to_markdown(save_path=str(out))
                    for md in sorted(set(out.glob("*.md")) - before):
                        tables += md_tables(md.read_text(encoding="utf-8", errors="ignore"))
                        md.unlink()
                    if tables:
                        target = out / (src.stem + ".xlsx")
                        tables_to_xlsx(tables, target)
                        self.say(f"完成：{target}（{len(tables)} 个表）")
                    else:
                        self.say(f"完成但没解析出表格，看 {out} 里的 .md 原文")
                else:
                    before = set(out.glob("*.xlsx"))
                    for res in pipe.predict(str(src)):
                        res.save_to_xlsx(save_path=str(out))
                    xlsx = sorted(set(out.glob("*.xlsx")) - before)
                    if len(xlsx) > 1:
                        # one file per detected table -> merge into one workbook
                        from openpyxl import Workbook, load_workbook
                        merged = Workbook(); merged.remove(merged.active)
                        for n, p in enumerate(xlsx, 1):
                            ws = merged.create_sheet(f"表{n}")
                            for row in load_workbook(p).active.iter_rows(values_only=True):
                                ws.append(list(row))
                            _autofit(ws)
                        target = out / (src.stem + ".xlsx")
                        merged.save(target)
                        for p in xlsx:
                            if p != target:
                                p.unlink()
                        xlsx = [target]
                    self.say(f"完成：{out}  Excel: {[p.name for p in xlsx] or '没检测到表格'}")
                self.last_out = out
            self.after(0, lambda: self.open_btn.config(state="normal"))
        except Exception:
            self.say("出错了：\n" + traceback.format_exc())
            self.after(0, lambda: messagebox.showerror("转换失败", "看窗口日志，把最后几行发给 Muse"))
        finally:
            self.busy = False
            self.after(0, lambda: (self.btn.config(state="normal"),
                                   self.status.config(text="电脑准备卖命中")))

    def open_out(self):
        if self.last_out:
            os.startfile(self.last_out)  # Windows only

if __name__ == "__main__":
    App().mainloop()
