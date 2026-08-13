# -*- coding: utf-8 -*-
"""
Excel 工作流整合工具（互動式 UI 版）
======================================
把下面 3 支客製化腳本整合成一個圖形介面工具，透過填表單設定參數，
不用每次都改程式碼：

  1. 拆分活頁簿工作表（Split）      - 原 split_excel_sheets_有圖片用.py
  2. 複製工作表（整張取代）          - 把範例檔某張工作表整張取代目標檔對應的工作表
  3. Excel 轉 PDF（合併工作表）      - 原 convert_excel_to_pdf.py
  4. PDF 蓋印章（可視化拖曳預覽）    - 原 stamp_with_image.py
  5. 總覽 / 自動化（Pipeline）       - 一鍵依序執行以上 4 步驟

【關於「複製工作表」】
  這個分頁不是逐格複製值，而是把目標檔指定的工作表「整張」換成範例檔
  對應工作表的完整複製（內容、格式、合併儲存格全部一起換），等同於手動
  「Ctrl+A/Ctrl+C 到範例工作表，Ctrl+V 到目標工作表」，不會有「範例跟
  目標列數對不齊、值貼歪」的問題。可以指定幾個儲存格（例如文件號）維持
  目標原本的值不被覆蓋。

  如果你需要的是「只複製指定的幾個儲存格/範圍」這種更細緻的規則式複製
  （不是整張取代），請改用另一支獨立工具 data_format_copy_tool.py。

【新增功能】
  - Pipeline 分頁：可勾選要跑哪幾步，並「自動串接資料夾」
    （拆分輸出 -> 複製工作表 -> PDF來源 -> PDF輸出 -> 蓋章來源）。
  - 具名設定檔（Profiles）：上方工具列可以把目前所有分頁的參數
    「另存為範本」（例如「A公司-消防監測表」），之後用下拉選單
    一鍵切換/載入，不會互相覆蓋。
  - 拆分 / 複製工作表分頁都有「預覽(乾跑)」按鈕，執行前先列出會產生
    /覆蓋哪些檔案，確認沒問題再真正執行。
  - 蓋章分頁：可勾選「執行前自動備份」，會把原始 PDF 複製一份到
    `_backup/<時間戳>/` 子資料夾，蓋錯也能一鍵找回原檔。
  - 蓋章分頁：印章方框可依「頁面尺寸」存成範本庫，不同版型的
    PDF 會自動套用對應方框，不用每個專案重新拖曳一次。

【執行環境需求】
  - Windows 電腦，且已安裝 Microsoft Excel
    （Split / 複製工作表分頁使用 xlwings；PDF 分頁使用 win32com）
  - Python 套件（第一次使用前安裝一次）：
        pip install xlwings pywin32 pymupdf pillow openpyxl

【使用方式】
    python excel_workflow_tool.py

  上方分頁依序對應 4 個步驟 + 1 個總覽分頁，各分頁都有獨立的
  「設定」與「執行」，設定會自動存到同資料夾的 workflow_config.json，
  下次開啟會記住上次的狀態；具名範本另外存在 profiles.json。

【注意】
  - 每個步驟都是獨立工具，你可以只用其中一個分頁，不用整套跑完。
  - 執行 Split / 複製工作表 / PDF 轉檔時，會用 Excel 自動化開檔，執行前
    請先關閉所有 Excel 視窗，避免衝突。
  - 蓋印章分頁不需要 Excel，只需要 PyMuPDF + Pillow。
  - 「預覽(乾跑)」只會讀取檔案，不會寫入/覆蓋任何東西。
"""

import os
import sys
import glob
import shutil
import tempfile
import json
import time
import threading
import queue

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ---------------------------------------------------------------
# 選用套件：分頁會各自檢查，缺少時只停用該分頁的執行按鈕並提示安裝方式
# ---------------------------------------------------------------
try:
    import xlwings as xw
except ImportError:
    xw = None

try:
    import win32com.client as win32
    import win32com
    import pythoncom
except ImportError:
    win32 = None
    win32com = None
    pythoncom = None

try:
    import pymupdf as fitz  # PyMuPDF；新版套件叫 pymupdf，"fitz" 是舊名稱、官方已標記棄用
except ImportError:
    try:
        import fitz  # 相容較舊版的 PyMuPDF（還沒有 pymupdf 這個模組名稱）
    except ImportError:
        fitz = None

try:
    from PIL import Image, ImageTk
except ImportError:
    Image = None
    ImageTk = None

try:
    import openpyxl  # 只用來做「預覽(乾跑)」時快速讀取工作表名稱/儲存格值，不會寫入檔案
except ImportError:
    openpyxl = None


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(SCRIPT_DIR, "workflow_config.json")
PROFILES_PATH = os.path.join(SCRIPT_DIR, "profiles.json")


def load_config():
    if os.path.isfile(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_config(cfg):
    _save_json_atomically(CONFIG_PATH, cfg)


def load_profiles():
    """具名範本庫：{profile_name: full_config_dict}"""
    if os.path.isfile(PROFILES_PATH):
        try:
            with open(PROFILES_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_profiles(profiles):
    _save_json_atomically(PROFILES_PATH, profiles)


def _save_json_atomically(path, data):
    """避免程式中斷時留下半寫入的設定檔。"""
    fd, tmp_path = tempfile.mkstemp(prefix=".workflow_", suffix=".json", dir=os.path.dirname(path))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_path, path)
    except Exception:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise


def show_table_dialog(parent, title, columns, rows, col_widths=None):
    """通用的「唯讀表格預覽」小視窗，給乾跑(dry-run)結果用。"""
    win = tk.Toplevel(parent)
    win.title(title)
    win.geometry("760x460")

    frame = ttk.Frame(win, padding=8)
    frame.pack(fill="both", expand=True)

    tree = ttk.Treeview(frame, columns=columns, show="headings")
    for i, col in enumerate(columns):
        tree.heading(col, text=col)
        w = col_widths[i] if col_widths and i < len(col_widths) else 140
        tree.column(col, width=w)
    vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")

    for row in rows:
        tree.insert("", "end", values=row)

    ttk.Button(win, text="關閉", command=win.destroy).pack(pady=6)
    return win


def show_checklist_dialog(parent, title, items):
    """互動式核取清單：items 是 [(key, 顯示文字, 預設是否勾選), ...]。
    使用者按「確定」後，回傳被勾選的 key 集合；按「取消」回傳 None。
    這是個 modal 對話框，呼叫端用 parent.wait_window(win) 等待後讀取 win.result。"""
    win = tk.Toplevel(parent)
    win.title(title)
    win.geometry("640x480")
    win.transient(parent)
    win.grab_set()
    win.result = None

    top = ttk.Frame(win, padding=8)
    top.pack(fill="x")
    ttk.Label(top, text="取消勾選的項目，執行時會被跳過：").pack(side="left")

    canvas = tk.Canvas(win, borderwidth=0, highlightthickness=0)
    vsb = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
    inner = ttk.Frame(canvas)
    inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.configure(yscrollcommand=vsb.set)
    canvas.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=4)
    vsb.pack(side="right", fill="y")

    check_vars = {}
    for key, label, checked in items:
        var = tk.BooleanVar(value=checked)
        check_vars[key] = var
        ttk.Checkbutton(inner, text=label, variable=var).pack(anchor="w", padx=6, pady=2)

    def select_all(value):
        for var in check_vars.values():
            var.set(value)

    btn_row = ttk.Frame(win, padding=8)
    btn_row.pack(fill="x")
    ttk.Button(btn_row, text="全選", command=lambda: select_all(True)).pack(side="left", padx=4)
    ttk.Button(btn_row, text="全不選", command=lambda: select_all(False)).pack(side="left", padx=4)

    def on_ok():
        win.result = {key for key, var in check_vars.items() if var.get()}
        win.destroy()

    def on_cancel():
        win.result = None
        win.destroy()

    ttk.Button(btn_row, text="確定，套用此選擇", command=on_ok).pack(side="right", padx=4)
    ttk.Button(btn_row, text="取消", command=on_cancel).pack(side="right", padx=4)
    win.protocol("WM_DELETE_WINDOW", on_cancel)

    parent.wait_window(win)
    return win.result


def pick_file(entry, filetypes):
    path = filedialog.askopenfilename(filetypes=filetypes)
    if path:
        entry.delete(0, tk.END)
        entry.insert(0, path)


def pick_folder(entry):
    path = filedialog.askdirectory()
    if path:
        entry.delete(0, tk.END)
        entry.insert(0, path)


class LogBox(ttk.Frame):
    """A scrolled text box + a thread-safe queue for logging from worker threads."""

    def __init__(self, master):
        super().__init__(master)
        self.text = tk.Text(self, height=12, wrap="word", state="disabled",
                             bg="#111318", fg="#d8dee9", insertbackground="#d8dee9")
        sb = ttk.Scrollbar(self, command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        self.text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.q = queue.Queue()
        self.after(150, self._poll)

    def log(self, msg):
        self.q.put(str(msg))

    def _poll(self):
        while True:
            try:
                msg = self.q.get_nowait()
            except queue.Empty:
                break
            self.text.configure(state="normal")
            self.text.insert("end", msg + "\n")
            self.text.see("end")
            self.text.configure(state="disabled")
        self.after(150, self._poll)


def run_in_thread(fn, on_done=None):
    def wrapper():
        try:
            fn()
        finally:
            if on_done:
                schedule_ui(on_done)
    t = threading.Thread(target=wrapper, daemon=True)
    t.start()
    return t


def create_excel_app(visible=False, add_book=False):
    """建立 xlwings App；偵測到 pywin32 COM 快取損毀時自動清除並重試一次。"""
    if xw is None:
        raise RuntimeError("未安裝 xlwings")
    try:
        return xw.App(visible=visible, add_book=add_book)
    except AttributeError as e:
        if "CLSIDToPackageMap" not in str(e) or win32com is None:
            raise
        cache_path = getattr(win32com, "__gen_path__", "")
        if not cache_path or not os.path.isdir(cache_path):
            raise
        # gen_py 只存 pywin32 自動產生的 COM 包裝碼，可安全重新建立。
        shutil.rmtree(cache_path)
        for module_name in list(sys.modules):
            if module_name.startswith("win32com.gen_py"):
                sys.modules.pop(module_name, None)
        return xw.App(visible=visible, add_book=add_book)


UI_TASKS = queue.Queue()


def schedule_ui(fn, *args, **kwargs):
    """由背景工作排程 UI 更新；實際執行一律在 Tk 主執行緒。"""
    UI_TASKS.put((fn, args, kwargs))


def unique_output_path(path):
    """回傳不會覆寫既有檔案的輸出路徑。"""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    counter = 1
    while os.path.exists(f"{base}({counter}){ext}"):
        counter += 1
    return f"{base}({counter}){ext}"


# =================================================================
# 共用小工具（工作表/檔案清單解析；「工作表」欄位全工具統一採用
# 0 起算：留空＝第一個、0＝第一個、1＝第二個…，名稱或索引皆可）
# =================================================================

def get_workbook_sheet_names(path):
    """開啟一次 Excel（背景執行），讀取檔案的工作表名稱清單，讀完即關閉。
    用於規則對話框，讓「指定工作表」可以用選的而不用手打。"""
    app = create_excel_app(visible=False, add_book=False)
    app.display_alerts = False
    try:
        wb = app.books.open(path, update_links=False, read_only=True)
        try:
            return [s.name for s in wb.sheets]
        finally:
            wb.close()
    finally:
        app.quit()
def resolve_single_sheet(wb, sheet_ref):
    """sheet_ref: 留空＝第一個 / 數字字串＝依位置索引(0起算) / 其他＝依名稱。（xlwings 版）"""
    sheet_ref = (sheet_ref or "").strip()
    if not sheet_ref:
        return wb.sheets[0]
    try:
        idx = int(sheet_ref)
        return wb.sheets[idx]
    except ValueError:
        pass
    try:
        return wb.sheets[sheet_ref]
    except Exception:
        raise ValueError(f"找不到工作表「{sheet_ref}」")
def resolve_single_sheet_openpyxl(wb, sheet_ref):
    """同 resolve_single_sheet，但用於 openpyxl 唯讀預覽（不需要真的開 Excel）。"""
    sheet_ref = (sheet_ref or "").strip()
    if not sheet_ref:
        return wb.worksheets[0]
    try:
        idx = int(sheet_ref)
        return wb.worksheets[idx]
    except ValueError:
        pass
    try:
        return wb[sheet_ref]
    except Exception:
        raise ValueError(f"找不到工作表「{sheet_ref}」")
def glob_excel_files(folder):
    """掃描資料夾內的 .xlsx/.xlsm/.xls（排除暫存的 ~$ 檔），排序後回傳路徑清單。"""
    files = []
    for pattern in ("*.xlsx", "*.xlsm", "*.xls"):
        files.extend(glob.glob(os.path.join(folder, pattern)))
    return sorted(f for f in files if not os.path.basename(f).startswith("~$"))

def resolve_effective_source_files(cfg):
    """根據 tab 的 collect_config() 決定「這次實際要處理的檔案清單」：
    有填「來源資料夾」（Pipeline自動串接用）就優先重新掃描該資料夾（延遲到執行當下才glob，
    確保抓得到前一步驟剛產生的檔案）；否則使用手動挑選的靜態清單。"""
    source_folder = (cfg.get("source_folder") or "").strip()
    if source_folder:
        return glob_excel_files(source_folder)
    return list(cfg.get("file_list", []))


def glob_pdf_files(folder):
    """掃描資料夾內的 .pdf（排除暫存的 ~$ 檔），排序後回傳路徑清單（蓋章分頁專用）。"""
    files = glob.glob(os.path.join(folder, "*.pdf"))
    return sorted(f for f in files if not os.path.basename(f).startswith("~$"))


def resolve_effective_pdf_files(cfg):
    """同 resolve_effective_source_files，但掃描 .pdf（蓋章分頁專用，跟 Excel 用的
    resolve_effective_source_files 分開命名，避免同名但邏輯不同互相搞混）。"""
    source_folder = (cfg.get("source_folder") or "").strip()
    if source_folder:
        return glob_pdf_files(source_folder)
    return list(cfg.get("file_list", []))
# =================================================================
# 共用 UI 元件（統一各分頁的排版對齊、必填提示、可摺疊區塊、狀態列）
# =================================================================

_STATUS_VAR_HOLDER = {"var": None}


def set_status(text):
    """更新視窗最下方的狀態列文字；App 尚未建立好之前呼叫會被安靜忽略。"""
    var = _STATUS_VAR_HOLDER.get("var")
    if var is not None:
        try:
            var.set(text)
        except tk.TclError:
            pass


def configure_ttk_styles():
    """建立必填欄位提示用的紅框樣式；不同主題支援程度不同，失敗就安靜略過，不影響功能。"""
    style = ttk.Style()
    try:
        style.configure("Invalid.TEntry", fieldbackground="#fff0f0")
        style.map("Invalid.TEntry", fieldbackground=[("focus", "#fff0f0")])
    except Exception:
        pass


def form_row(parent, row, label_text, var=None, width=58, browse=None, filetypes=None,
             label_width=26, entry=None):
    """建立一列「標籤（固定寬度、右對齊）＋輸入框（左緣對齊、自動延伸）＋(可選)瀏覽鈕」，
    所有分頁統一用這個排版，欄位才會整齊對齊，不會因為標籤文字長短不一而歪掉。"""
    ttk.Label(parent, text=label_text, width=label_width, anchor="e").grid(
        row=row, column=0, sticky="e", padx=(0, 6), pady=3)
    if entry is None:
        entry = ttk.Entry(parent, textvariable=var, width=width) if var is not None \
            else ttk.Entry(parent, width=width)
    entry.grid(row=row, column=1, sticky="we", pady=3)
    if browse == "file":
        ttk.Button(parent, text="瀏覽...", command=lambda: pick_file(entry, filetypes or [("All files", "*.*")])
                   ).grid(row=row, column=2, padx=(4, 0), pady=3)
    elif browse == "folder":
        ttk.Button(parent, text="瀏覽...", command=lambda: pick_folder(entry)
                   ).grid(row=row, column=2, padx=(4, 0), pady=3)
    parent.grid_columnconfigure(1, weight=1)
    return entry


def bind_required_entry(entry, is_valid_fn):
    """欄位失焦時即時檢查是否已正確填寫，沒填/不合法時欄位套用淡紅色底提示，
    不用等按下「執行」跳錯誤視窗才知道漏填了什麼。回傳檢查函式，
    方便呼叫端在按下執行時手動觸發一次，一次看到所有沒填好的欄位。"""
    def _check(event=None):
        try:
            valid = bool(is_valid_fn())
        except Exception:
            valid = False
        try:
            entry.configure(style="Invalid.TEntry" if not valid else "TEntry")
        except tk.TclError:
            pass
        return valid
    entry.bind("<FocusOut>", _check)
    return _check


class CollapsibleSection(ttk.Frame):
    """可摺疊區塊：標題列（含展開/收合箭頭），點擊可切換內容顯示/隱藏。
    不常用的進階設定預設收合，讓分頁一打開只看到最常用的欄位，畫面更清爽。
    用法：section = CollapsibleSection(parent, "進階設定")；把內容 pack/grid 進 section.body。"""

    def __init__(self, master, title, expanded=False):
        super().__init__(master)
        self._expanded = expanded
        header = ttk.Frame(self)
        header.pack(fill="x")
        self.toggle_btn = ttk.Button(header, text=self._arrow(), width=3, command=self.toggle)
        self.toggle_btn.pack(side="left")
        ttk.Label(header, text=title, font=("TkDefaultFont", 9, "bold")).pack(side="left", padx=4)
        self.body = ttk.Frame(self, padding=(20, 4, 0, 4))
        if expanded:
            self.body.pack(fill="x")

    def _arrow(self):
        return "▼" if self._expanded else "▶"

    def toggle(self):
        self._expanded = not self._expanded
        self.toggle_btn.config(text=self._arrow())
        if self._expanded:
            self.body.pack(fill="x")
        else:
            self.body.pack_forget()


# =================================================================
# 可捲動分頁容器（讓每個分頁的整個功能區都能上下捲動，不只內部小清單能捲）
# =================================================================
class ScrollableTabHost(ttk.Frame):
    """把一個分頁包進「Canvas + 垂直捲軸 + 滑鼠滾輪」的可捲動容器。

    用法：ScrollableTabHost(notebook, SplitTab, cfg, ...其餘 tab 建構子參數)
    取代原本直接 SplitTab(notebook, cfg) 再 notebook.add(...) 的寫法。

    對外表現：這個 Host 物件本身就加進 Notebook；外部程式碼想存取分頁內部的
    屬性/方法（例如 host.collect_config()、host.output_entry、host.worker）時，
    一律透過 __getattr__ 轉發給實際的分頁物件（self.tab），所以呼叫端完全不用
    區分「這是 Host 還是分頁本身」，寫法跟以前一樣。
    """

    def __init__(self, master, tab_class, cfg, *extra_args):
        super().__init__(master)

        canvas = tk.Canvas(self, highlightthickness=0)
        vsb = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self.tab = tab_class(canvas, cfg, *extra_args)
        window_id = canvas.create_window((0, 0), window=self.tab, anchor="nw")

        def on_tab_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
        self.tab.bind("<Configure>", on_tab_configure)

        def on_canvas_configure(event):
            canvas.itemconfig(window_id, width=event.width)
        canvas.bind("<Configure>", on_canvas_configure)

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind_wheel(_event):
            canvas.bind_all("<MouseWheel>", _on_mousewheel)

        def _unbind_wheel(_event):
            canvas.unbind_all("<MouseWheel>")

        # 滑鼠移到這個分頁上才綁定滾輪，離開就解除，避免多個分頁互相搶滾輪事件
        canvas.bind("<Enter>", _bind_wheel)
        canvas.bind("<Leave>", _unbind_wheel)

    def __getattr__(self, name):
        # 只有在 Host 本身找不到這個屬性/方法時才會呼叫到這裡，轉發給實際的分頁物件。
        return getattr(self.tab, name)


# =================================================================
# TAB 1 - SPLIT EXCEL SHEETS
# =================================================================
class SplitTab(ttk.Frame):
    KEY = "split"

    def __init__(self, master, cfg):
        super().__init__(master, padding=12)
        self.cfg = cfg.get(self.KEY, {})
        self.excluded_files = set()   # 使用者在「預覽(乾跑)」核取清單裡取消勾選、要跳過不產生的檔名
        self._exclude_signature = None  # 記錄套用排除清單當下的設定，設定改變就清空避免誤用

        row = 0
        self.source_entry = form_row(self, row, "來源活頁簿檔案：", width=58,
                                      browse="file", filetypes=[("Excel files", "*.xlsx *.xlsm")])
        self.source_entry.insert(0, self.cfg.get("source_file", ""))
        self._check_source = bind_required_entry(
            self.source_entry, lambda: os.path.isfile(self.source_entry.get().strip()))
        row += 1

        self.output_entry = form_row(self, row, "輸出資料夾：", width=58, browse="folder")
        self.output_entry.insert(0, self.cfg.get("output_folder", SCRIPT_DIR))
        row += 1
        ttk.Label(
            self, text="（單獨使用本分頁時手動填寫；使用 Pipeline 工作資料夾時，執行當下會自動換成\n"
                       "「01_拆分」子資料夾，這裡填的值不受影響）",
            foreground="#888", justify="left"
        ).grid(row=row, column=1, columnspan=2, sticky="w", padx=(0, 0))
        row += 1

        self.group_size = tk.IntVar(value=self.cfg.get("group_size", 3))
        ttk.Label(self, text="每份幾個工作表（拆分循環）：", width=26, anchor="e").grid(
            row=row, column=0, sticky="e", padx=(0, 6), pady=3)
        ttk.Spinbox(self, from_=1, to=50, textvariable=self.group_size, width=6).grid(
            row=row, column=1, sticky="w", pady=3)
        row += 1

        self.delimiter = tk.StringVar(value=self.cfg.get("delimiter", "-"))
        ttk.Label(self, text="工作表名稱分隔符號：", width=26, anchor="e").grid(
            row=row, column=0, sticky="e", padx=(0, 6), pady=3)
        ttk.Entry(self, textvariable=self.delimiter, width=6).grid(row=row, column=1, sticky="w", pady=3)
        row += 1

        help_txt = (
            "取名樣板：用「最後一個工作表名稱」依上面分隔符號切開後的片段來組合。\n"
            "可用 {0} {1} {2} ... 代表切開後的第 N 段；{group_index} 代表這是第幾組(從1開始)；\n"
            "{last_sheet_name} 代表整個名稱（未切開）。\n"
            "範例：工作表名稱 50-FM-4424，樣板 {0}-SFDS-{1}{2}_1  =>  50-SFDS-FM4424_1"
        )
        ttk.Label(self, text=help_txt, foreground="#888", justify="left").grid(
            row=row, column=0, columnspan=3, sticky="w", pady=(6, 0))
        row += 1

        self.name_template = tk.StringVar(
            value=self.cfg.get("name_template", "{0}-SFDS-{1}{2}_1"))
        ttk.Label(self, text="取名樣板：", width=26, anchor="e").grid(
            row=row, column=0, sticky="e", padx=(0, 6), pady=3)
        ttk.Entry(self, textvariable=self.name_template, width=40).grid(
            row=row, column=1, sticky="w", pady=3)
        row += 1

        btn_row = ttk.Frame(self)
        btn_row.grid(row=row, column=0, columnspan=3, pady=8, sticky="w")
        ttk.Button(btn_row, text="預覽(乾跑)", command=self.on_dry_run).pack(side="left", padx=(0, 6))
        self.run_btn = ttk.Button(btn_row, text="開始拆分", command=self.on_run)
        self.run_btn.pack(side="left")
        if xw is None:
            self.run_btn.state(["disabled"])
            ttk.Label(btn_row, text="  未安裝 xlwings，請先 pip install xlwings pywin32",
                      foreground="red").pack(side="left")
        row += 1

        self.log = LogBox(self)
        self.log.grid(row=row, column=0, columnspan=3, sticky="nsew", pady=(6, 0))
        self.grid_rowconfigure(row, weight=1)
        self.grid_columnconfigure(1, weight=1)

    def collect_config(self):
        return {
            "source_file": self.source_entry.get().strip(),
            "output_folder": self.output_entry.get().strip(),
            "group_size": self.group_size.get(),
            "delimiter": self.delimiter.get(),
            "name_template": self.name_template.get(),
        }

    def build_filename(self, last_sheet_name, group_index, delimiter, template):
        parts = last_sheet_name.split(delimiter) if delimiter else [last_sheet_name]
        try:
            return template.format(*parts, group_index=group_index,
                                    last_sheet_name=last_sheet_name)
        except (IndexError, KeyError):
            return f"{last_sheet_name}_{group_index}"

    def _current_signature(self, cfg):
        return (cfg["source_file"], cfg["group_size"], cfg["delimiter"], cfg["name_template"])

    def on_dry_run(self):
        cfg = self.collect_config()
        if not os.path.isfile(cfg["source_file"]):
            messagebox.showerror("錯誤", "請選擇有效的來源活頁簿檔案")
            return
        if openpyxl is None:
            messagebox.showerror(
                "缺少套件",
                "預覽(乾跑)需要 openpyxl 讀取工作表名稱，請先:\n    pip install openpyxl")
            return
        try:
            wb = openpyxl.load_workbook(cfg["source_file"], read_only=True)
            sheet_names = wb.sheetnames
            wb.close()
        except Exception as e:
            messagebox.showerror("讀取失敗", str(e))
            return

        signature = self._current_signature(cfg)
        if self.excluded_files and signature != self._exclude_signature:
            self.excluded_files.clear()
            messagebox.showinfo("提示", "偵測到來源檔案或分組設定已變更，先前設定的排除清單已重置，請重新確認。")

        group_size = max(1, int(cfg["group_size"]))
        delimiter = cfg["delimiter"]
        template = cfg["name_template"]
        output_folder = cfg["output_folder"] or SCRIPT_DIR

        items = []
        group_start = 0
        file_count = 0
        while group_start < len(sheet_names):
            group_end = min(group_start + group_size, len(sheet_names))
            group_names = sheet_names[group_start:group_end]
            file_count += 1
            file_name = self.build_filename(group_names[-1], file_count, delimiter, template) + ".xlsx"
            exists = os.path.exists(os.path.join(output_folder, file_name))
            label = f"{file_name}  -  包含: {'、'.join(group_names)}" + ("　[將覆蓋既有檔案]" if exists else "")
            checked = file_name not in self.excluded_files
            items.append((file_name, label, checked))
            group_start = group_end

        result = show_checklist_dialog(self, f"預覽：將產生 {file_count} 個檔案（取消勾選可排除不需要的檔案）", items)
        if result is None:
            return  # 使用者按了取消，維持原本的排除清單不變

        all_names = {key for key, _, _ in items}
        self.excluded_files = all_names - result
        self._exclude_signature = signature
        if self.excluded_files:
            messagebox.showinfo(
                "已套用選擇",
                f"已排除 {len(self.excluded_files)} 個檔案，按「開始拆分」時會自動跳過：\n" +
                "\n".join(sorted(self.excluded_files))
            )

    def on_run(self):
        cfg = self.collect_config()
        if not self._check_source():
            messagebox.showerror("錯誤", "請選擇有效的來源活頁簿檔案")
            return
        summary = (
            f"來源檔案：{os.path.basename(cfg['source_file'])}\n"
            f"輸出資料夾：{cfg['output_folder'] or SCRIPT_DIR}\n"
            f"每份幾個工作表：{cfg['group_size']}\n"
            f"取名樣板：{cfg['name_template']}"
        )
        if not messagebox.askyesno("確認執行", summary + "\n\n確定要開始拆分嗎？"):
            return
        set_status("執行中：拆分工作表...")
        self.run_btn.state(["disabled"])
        run_in_thread(lambda: self.worker(cfg), on_done=lambda: self.after(0, lambda: self.run_btn.state(["!disabled"])))

    def worker(self, cfg):
        log = self.log.log
        source_file = cfg["source_file"]
        output_folder = cfg["output_folder"]
        group_size = max(1, int(cfg["group_size"]))
        delimiter = cfg["delimiter"]
        template = cfg["name_template"]

        os.makedirs(output_folder, exist_ok=True)
        start = time.time()

        if pythoncom:
            pythoncom.CoInitialize()
        app = create_excel_app(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        shell_path = None
        src_wb = None
        try:
            try:
                app.calculation = "manual"
            except Exception:
                pass

            source_ext = os.path.splitext(source_file)[1].lower() or ".xlsx"
            fd, shell_path = tempfile.mkstemp(prefix="_shell_temp_", suffix=source_ext, dir=output_folder)
            os.close(fd)
            log("建立殼(shell)範本...")
            shutil.copy2(source_file, shell_path)
            shell_wb = app.books.open(shell_path)
            shell_names = [s.name for s in shell_wb.sheets]
            keep = shell_names[0]
            for name in shell_names[1:]:
                shell_wb.sheets[name].delete()
            remaining = shell_wb.sheets[keep]
            if remaining.api.Visible != -1:
                remaining.api.Visible = -1
            shell_wb.save()
            shell_wb.close()

            log("開啟來源檔案...")
            src_wb = app.books.open(source_file)
            sheet_names = [s.name for s in src_wb.sheets]
            total = len(sheet_names)
            log(f"共 {total} 個工作表，每 {group_size} 個一組")

            group_start = 0
            file_count = 0
            while group_start < total:
                group_end = min(group_start + group_size, total)
                group_names = sheet_names[group_start:group_end]
                idx = file_count + 1
                file_name = self.build_filename(group_names[-1], idx, delimiter, template) + source_ext
                target_path = os.path.join(output_folder, file_name)

                if file_name in self.excluded_files:
                    log(f"已在預覽中排除，略過：{file_name}")
                    file_count += 1
                    group_start = group_end
                    continue

                if os.path.abspath(target_path) == os.path.abspath(source_file):
                    log(f"警告：輸出檔名與來源檔相同，略過並改名為 _split{idx}")
                    target_path = os.path.join(output_folder, f"_split{idx}{source_ext}")

                original_target = target_path
                target_path = unique_output_path(target_path)
                if target_path != original_target:
                    log(f"輸出檔已存在，改用不覆寫名稱：{os.path.basename(target_path)}")

                log(f"處理群組 {group_names} -> {os.path.basename(target_path)}")
                shutil.copy2(shell_path, target_path)
                new_wb = app.books.open(target_path)
                placeholder_names = [s.name for s in new_wb.sheets]

                last_shell_api = new_wb.sheets[new_wb.sheets.count - 1].api
                src_wb.api.Worksheets(list(group_names)).Copy(After=last_shell_api)

                for name in placeholder_names:
                    new_wb.sheets[name].delete()

                new_wb.save()
                new_wb.close()
                file_count += 1
                group_start = group_end

            src_wb.close()
            src_wb = None
            elapsed = time.time() - start
            log(f"\n完成！共產生 {file_count} 個檔案，耗時 {elapsed:.1f} 秒")
            log(f"輸出資料夾：{output_folder}")
            set_status(f"就緒（上次拆分：完成，產生 {file_count} 個檔案）")
        except Exception as e:
            log(f"發生錯誤：{e}")
            set_status(f"就緒（上次拆分：發生錯誤 - {e}）")
        finally:
            if src_wb is not None:
                try:
                    src_wb.close()
                except Exception:
                    pass
            if shell_path and os.path.exists(shell_path):
                try:
                    os.remove(shell_path)
                except OSError:
                    pass
            try:
                app.quit()
            except Exception:
                pass
            if pythoncom:
                pythoncom.CoUninitialize()


def apply_sheet_replace(sample_wb, target_wb, sample_sheet_ref, target_sheet_ref, preserve_tokens):
    """把 target_wb 裡指定的工作表，整張換成 sample_wb 對應工作表的完整複製
    （內容、格式、合併儲存格、欄寬列高全部一起換 —— 等同「在範例工作表按 Ctrl+A/Ctrl+C，
    到目標工作表按 Ctrl+V」），換完後再把 preserve_tokens 指定的儲存格寫回「換之前」
    目標原本的值。這個做法不會有「逐格複製時範例/目標列數對不齊、值貼歪」的問題，
    因為整張工作表（含結構）直接被取代，不是照座標一格一格填值。

    回傳 (preserved, failed)：
    preserved 是成功保留的 [(位址, 值), ...]；
    failed 是寫回失敗的 [(位址, 錯誤原因), ...]（通常是合併儲存格的非錨點位置，
    Excel 不允許單獨寫入，這種情況會記錄下來但不會讓整個流程中斷）。"""
    sample_ws = resolve_single_sheet(sample_wb, sample_sheet_ref)
    target_ws = resolve_single_sheet(target_wb, target_sheet_ref)
    target_name = target_ws.name

    captured = []
    for token in preserve_tokens:
        token = (token or "").strip()
        if not token:
            continue
        try:
            val = target_ws.range(token).value
        except Exception:
            val = None
        captured.append((token, val))

    app_api = target_wb.app.api
    prev_alerts = app_api.DisplayAlerts
    app_api.DisplayAlerts = False
    try:
        # 整張複製 sample_ws，插入到 target_ws 前面，再刪掉舊的 target_ws，
        # 最後把新插入的工作表改回原本的名稱，位置/名稱對外看起來完全沒變。
        sample_ws.api.Copy(Before=target_ws.api)
        new_sheet_api = app_api.ActiveSheet
        target_ws.api.Delete()
        new_sheet_api.Name = target_name
    finally:
        app_api.DisplayAlerts = prev_alerts

    new_ws = target_wb.sheets[target_name]
    preserved, failed = [], []
    for token, val in captured:
        try:
            new_ws.range(token).value = val
            preserved.append((token, val))
        except Exception as e:
            failed.append((token, str(e)))

    return preserved, failed


# =================================================================
# TAB 2 - 複製工作表（整張取代）
# =================================================================
class SheetCopyTab(ttk.Frame):
    """把範例檔的某張工作表「整張」取代目標檔對應的工作表（內容、格式、合併儲存格
    全部一起換），可指定幾個儲存格維持目標原值不變（例如文件號）。
    等同於手動「Ctrl+A/Ctrl+C 到範例工作表，Ctrl+V 到目標工作表，再改回幾個不想被
    覆蓋的儲存格」，不會有逐格複製時「範例跟目標列數對不齊」的錯位問題。"""

    KEY = "sheet_copy"

    def __init__(self, master, cfg):
        super().__init__(master, padding=12)
        self.cfg = cfg.get(self.KEY, {})
        self.file_list = list(self.cfg.get("file_list", []))
        self.sample_file_path = self.cfg.get("sample_file", "")
        self.sample_sheet_names = []
        self.preview_books = {}
        self.cancel_flag = threading.Event()

        main_split = ttk.Frame(self)
        main_split.pack(fill="both", expand=True)
        left = ttk.Frame(main_split)
        left.pack(side="left", fill="both", expand=True, padx=(0, 10))
        right = ttk.Frame(main_split, width=360)
        right.pack(side="left", fill="y")
        right.pack_propagate(False)

        # ---- 目標檔案清單 ----
        list_frame = ttk.LabelFrame(left, text="目標檔案清單（手動挑選，適合單獨使用本分頁）")
        list_frame.pack(fill="x", pady=(0, 8))
        btn_row = ttk.Frame(list_frame)
        btn_row.pack(anchor="w", padx=6, pady=4)
        ttk.Button(btn_row, text="新增檔案...", command=self._add_files).pack(side="left", padx=2)
        ttk.Button(btn_row, text="新增資料夾...", command=self._add_folder).pack(side="left", padx=2)
        ttk.Button(btn_row, text="移除選取項目", command=self._remove_selected_files).pack(side="left", padx=2)
        ttk.Button(btn_row, text="清空清單", command=self._clear_files).pack(side="left", padx=2)

        self.file_listbox = tk.Listbox(list_frame, selectmode="extended", height=5)
        self.file_listbox.pack(fill="x", padx=6, pady=4)
        for p in self.file_list:
            self.file_listbox.insert("end", p)
        self.file_listbox.bind("<Delete>", lambda e: self._remove_selected_files())
        self.file_count_label = ttk.Label(list_frame, text=f"已選取 {len(self.file_list)} 個檔案")
        self.file_count_label.pack(anchor="w", padx=6, pady=(0, 4))

        source_row = ttk.Frame(list_frame)
        source_row.pack(fill="x", padx=6, pady=(4, 6))
        ttk.Label(source_row, text="來源資料夾（Pipeline自動串接專用，執行當下才重新掃描；\n"
                                    "留空則使用上面的檔案清單，手動單獨使用本分頁時通常留空）：",
                  foreground="#888", justify="left").pack(anchor="w")
        row2 = ttk.Frame(list_frame)
        row2.pack(fill="x", padx=6, pady=(0, 6))
        self.source_folder_entry = ttk.Entry(row2, width=50)
        self.source_folder_entry.insert(0, self.cfg.get("source_folder", ""))
        self.source_folder_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(row2, text="瀏覽...", command=lambda: pick_folder(self.source_folder_entry)).pack(side="left")

        # ---- 範例檔案 ----
        sample_frame = ttk.LabelFrame(left, text="範例檔案（要拿來取代目標的來源）")
        sample_frame.pack(fill="x", pady=(0, 8))
        row = ttk.Frame(sample_frame)
        row.pack(anchor="w", padx=6, pady=6)
        ttk.Button(row, text="選擇範例檔案...", command=self._choose_sample_file).pack(side="left")
        ttk.Button(row, text="在 Excel 開啟範例檔案",
                   command=lambda: self._ensure_sample_excel_visible(self.sample_file_path)).pack(side="left", padx=6)
        self.sample_label = ttk.Label(row, text=os.path.basename(self.sample_file_path) or "（尚未選擇檔案）",
                                       foreground="#000000" if self.sample_file_path else "#777777")
        self.sample_label.pack(side="left", padx=8)
        if self.sample_file_path and xw is not None:
            try:
                self.sample_sheet_names = get_workbook_sheet_names(self.sample_file_path)
            except Exception:
                pass

        # ---- 進階：工作表指定（預設收合，留空＝都用第一個工作表）----
        sheet_section = CollapsibleSection(left, "進階：指定工作表（預設用第一個工作表）", expanded=False)
        sheet_section.pack(fill="x", pady=(0, 8))
        sheet_row = ttk.Frame(sheet_section.body)
        sheet_row.pack(anchor="w", fill="x")
        ttk.Label(sheet_row, text="範例工作表：").pack(side="left")
        self.sample_sheet_entry = ttk.Combobox(
            sheet_row, values=self._sheet_display_list(), width=26)
        self.sample_sheet_entry.pack(side="left", padx=(2, 20))
        if self.cfg.get("sample_sheet"):
            self.sample_sheet_entry.insert(0, self._sheet_display(self.cfg.get("sample_sheet", "")))

        ttk.Label(sheet_row, text="目標工作表：").pack(side="left")
        self.target_sheet_entry = ttk.Combobox(
            sheet_row, values=self._sheet_display_list(), width=26)
        self.target_sheet_entry.pack(side="left", padx=2)
        if self.cfg.get("target_sheet"):
            self.target_sheet_entry.insert(0, self._sheet_display(self.cfg.get("target_sheet", "")))

        ttk.Label(
            sheet_section.body,
            text="填「索引」（0 起算，例如第3個工作表填 2），不是名稱：範例檔跟目標檔的工作表\n"
                 "名稱常常不一樣，用索引才能正確對應。下拉選單會顯示「索引 (名稱)」方便你辨識\n"
                 "（名稱只是備註，實際存的是索引）；留空＝第一個工作表。",
            foreground="#888", justify="left"
        ).pack(anchor="w", pady=(6, 0))

        # ---- 進階：保留不被取代的儲存格（預設收合，留空＝不保留）----
        preserve_section = CollapsibleSection(left, "進階：保留不被取代的儲存格（例如文件號）", expanded=False)
        preserve_section.pack(fill="x", pady=(0, 8))
        ttk.Label(
            preserve_section.body,
            text="可填多個，逗號分隔，如 E7,AN7；也支援範圍如 A1:B2；留空＝不保留任何儲存格。\n"
                 "「從Excel抓取」：先自行開啟一份目標檔案，選取要保留的儲存格（可 Ctrl 多選）後再按。"
        ).pack(anchor="w")
        preserve_row = ttk.Frame(preserve_section.body)
        preserve_row.pack(anchor="w", pady=(4, 0), fill="x")
        self.preserve_entry = ttk.Entry(preserve_row, width=36)
        self.preserve_entry.pack(side="left")
        ttk.Button(preserve_row, text="從Excel抓取", command=self._grab_preserve_address).pack(side="left", padx=6)
        if self.cfg.get("preserve"):
            self.preserve_entry.insert(0, self.cfg.get("preserve", ""))

        # ---- 輸出方式 ----
        out_frame = ttk.LabelFrame(left, text="輸出方式")
        out_frame.pack(fill="x", pady=(0, 8))
        self.output_mode = tk.StringVar(value=self.cfg.get("output_mode", "new"))
        ttk.Radiobutton(out_frame, text="另存為新檔（原始檔案不會被更動）", variable=self.output_mode,
                         value="new", command=self._toggle_output_widgets).pack(anchor="w", padx=6, pady=2)
        ttk.Radiobutton(out_frame, text="覆寫原始檔案（無法復原，請先備份）", variable=self.output_mode,
                         value="overwrite", command=self._toggle_output_widgets).pack(anchor="w", padx=6, pady=2)

        row = ttk.Frame(out_frame)
        row.pack(anchor="w", padx=20, pady=2, fill="x")
        ttk.Label(row, text="輸出資料夾：").pack(side="left")
        self.output_folder_entry = ttk.Entry(row, width=40)
        self.output_folder_entry.insert(0, self.cfg.get("output_folder", SCRIPT_DIR))
        self.output_folder_entry.pack(side="left", padx=4)
        ttk.Button(row, text="瀏覽...", command=lambda: pick_folder(self.output_folder_entry)).pack(side="left")

        row2 = ttk.Frame(out_frame)
        row2.pack(anchor="w", padx=20, pady=2)
        ttk.Label(row2, text="檔名後綴：").pack(side="left")
        self.suffix_entry = ttk.Entry(row2, width=15)
        self.suffix_entry.insert(0, self.cfg.get("suffix", "_updated"))
        self.suffix_entry.pack(side="left", padx=4)

        # ---- 執行 / 取消 / 進度 / log（固定在右側，設定不管多長都看得到）----
        ttk.Label(right, text="執行", font=("TkDefaultFont", 10, "bold")).pack(anchor="w")
        btn_row = ttk.Frame(right)
        btn_row.pack(anchor="w", pady=(4, 6))
        ttk.Button(btn_row, text="預覽(乾跑)", command=self.on_dry_run).pack(side="left", padx=(0, 6))
        self.run_btn = ttk.Button(btn_row, text="開始執行", command=self.on_run)
        self.run_btn.pack(side="left", padx=2)
        self.cancel_btn = ttk.Button(btn_row, text="取消", command=self._cancel_run, state="disabled")
        self.cancel_btn.pack(side="left", padx=2)
        if xw is None:
            self.run_btn.state(["disabled"])
            ttk.Label(right, text="未安裝 xlwings，請先 pip install xlwings pywin32",
                      foreground="red", wraplength=340).pack(anchor="w")

        self.progress = ttk.Progressbar(right, mode="determinate")
        self.progress.pack(fill="x", pady=4)
        self.progress_label = ttk.Label(right, text="尚未開始")
        self.progress_label.pack(anchor="w")

        self.log_box = LogBox(right)
        self.log_box.pack(fill="both", expand=True, pady=(6, 0))

        self._toggle_output_widgets()

    # ---- 目標檔案清單 ----
    def _add_files(self):
        paths = filedialog.askopenfilenames(title="選擇 Excel 檔案",
                                             filetypes=[("Excel 檔案", "*.xlsx;*.xlsm;*.xls")])
        for p in paths:
            if p not in self.file_list:
                self.file_list.append(p)
                self.file_listbox.insert("end", p)
        self._update_file_count()

    def _add_folder(self):
        folder = filedialog.askdirectory(title="選擇資料夾")
        if not folder:
            return
        added = 0
        for f in glob_excel_files(folder):
            if f not in self.file_list:
                self.file_list.append(f)
                self.file_listbox.insert("end", f)
                added += 1
        self._update_file_count()
        if added == 0:
            messagebox.showinfo("提示", "此資料夾內沒有找到新的 Excel 檔案")

    def _remove_selected_files(self):
        selected = list(self.file_listbox.curselection())
        for idx in reversed(selected):
            path = self.file_listbox.get(idx)
            self.file_listbox.delete(idx)
            if path in self.file_list:
                self.file_list.remove(path)
        self._update_file_count()

    def _clear_files(self):
        self.file_listbox.delete(0, "end")
        self.file_list.clear()
        self._update_file_count()

    def _update_file_count(self):
        self.file_count_label.config(text=f"已選取 {len(self.file_list)} 個檔案")

    def _choose_sample_file(self):
        path = filedialog.askopenfilename(title="選擇範例檔案", filetypes=[("Excel 檔案", "*.xlsx;*.xlsm;*.xls")])
        if not path:
            return
        self.sample_file_path = path
        self.sample_label.config(text=os.path.basename(path), foreground="#000000")
        self.sample_sheet_names = []
        if xw is not None:
            try:
                self.sample_sheet_names = get_workbook_sheet_names(path)
                self.sample_sheet_entry["values"] = self._sheet_display_list()
                self.target_sheet_entry["values"] = self._sheet_display_list()
            except Exception as e:
                messagebox.showwarning("提示", f"無法讀取工作表清單（仍可手動輸入索引）：{e}")

    # ---- 工作表索引 <-> 顯示文字（「索引 (名稱)」，方便辨識，實際存的一律是索引） ----
    def _sheet_display_list(self):
        return [f"{i} ({name})" for i, name in enumerate(self.sample_sheet_names)]

    def _sheet_display(self, spec):
        spec = (spec or "").strip()
        if not spec:
            return ""
        if spec.lstrip("-").isdigit() and self.sample_sheet_names:
            idx = int(spec)
            if 0 <= idx < len(self.sample_sheet_names):
                return f"{idx} ({self.sample_sheet_names[idx]})"
        return spec

    @staticmethod
    def _parse_sheet_field(text):
        """把畫面上的「索引 (名稱)」格式解析回純索引；使用者也可以直接手打索引或名稱。"""
        text = (text or "").strip()
        if not text:
            return ""
        head = text.split(" (", 1)[0].strip()
        if head.lstrip("-").isdigit():
            return head
        return text

    # ---- Excel 互動選取（開啟可視視窗 + 抓取保留儲存格位址） ----
    def _ensure_sample_excel_visible(self, sample_path):
        if xw is None:
            messagebox.showerror("缺少套件", "尚未安裝 xlwings，請先執行 pip install xlwings")
            return None
        if not sample_path:
            messagebox.showwarning("提示", "請先選擇範例檔案")
            return None

        cached = self.preview_books.get(sample_path)
        if cached is not None:
            app, book = cached
            try:
                app.visible = True
                book.activate()
                return book
            except Exception:
                self.preview_books.pop(sample_path, None)

        try:
            app = create_excel_app(visible=True, add_book=False)
            book = app.books.open(sample_path, update_links=False)
            self.preview_books[sample_path] = (app, book)
            return book
        except Exception as e:
            messagebox.showerror("開啟失敗", f"無法開啟範例檔案：{e}")
            return None

    def close_preview_excel(self):
        for path, (app, book) in list(self.preview_books.items()):
            try:
                book.close()
            except Exception:
                pass
            try:
                app.quit()
            except Exception:
                pass
        self.preview_books.clear()

    def _grab_preserve_address(self):
        if xw is None:
            messagebox.showerror("缺少套件", "尚未安裝 xlwings，請先執行 pip install xlwings")
            return
        try:
            app = xw.apps.active
            if app is None:
                raise RuntimeError("找不到目前作用中的 Excel 視窗")
            sel = app.selection
            address = sel.address.replace("$", "")
        except Exception as e:
            messagebox.showwarning(
                "提示",
                f"無法讀取 Excel 目前選取範圍：{e}\n"
                f"請先自行開啟一份目標檔案，選取好要保留的儲存格後再按一次抓取。"
            )
            return

        self.preserve_entry.delete(0, "end")
        self.preserve_entry.insert(0, address)

    # ---- 輸出方式 / 執行控制（沿用其他分頁的一致外觀） ----
    def _toggle_output_widgets(self):
        state = "normal" if self.output_mode.get() == "new" else "disabled"
        self.output_folder_entry.config(state=state)
        self.suffix_entry.config(state=state)

    def _cancel_run(self):
        self.cancel_flag.set()
        self.log_box.log("已送出取消請求，將於目前檔案處理完後停止...")

    def _resolve_conflict(self, path):
        if not os.path.exists(path):
            return path
        base, ext = os.path.splitext(path)
        counter = 1
        while True:
            new_path = f"{base}({counter}){ext}"
            if not os.path.exists(new_path):
                return new_path
            counter += 1

    def _set_progress(self, current, total, filename):
        self.progress.config(maximum=total, value=current)
        self.progress_label.config(text=f"處理中 {current}/{total}：{filename}")

    def _finish_run(self, success_count, fail_count):
        self.run_btn.state(["!disabled"])
        self.cancel_btn.state(["disabled"])
        self.progress_label.config(text=f"完成：成功 {success_count} 個，失敗 {fail_count} 個")

    def collect_config(self):
        return {
            "file_list": list(self.file_list),
            "source_folder": self.source_folder_entry.get().strip(),
            "sample_file": self.sample_file_path,
            "sample_sheet": self._parse_sheet_field(self.sample_sheet_entry.get()),
            "target_sheet": self._parse_sheet_field(self.target_sheet_entry.get()),
            "preserve": self.preserve_entry.get().strip(),
            "output_mode": self.output_mode.get(),
            "output_folder": self.output_folder_entry.get().strip(),
            "suffix": self.suffix_entry.get().strip() or "_updated",
        }

    # ---- 預覽(乾跑)：openpyxl 唯讀讀取，不會寫入任何檔案 ----
    def on_dry_run(self):
        cfg = self.collect_config()
        if openpyxl is None:
            messagebox.showerror("缺少套件", "預覽(乾跑)需要 openpyxl，請先:\n    pip install openpyxl")
            return
        if not os.path.isfile(cfg["sample_file"]):
            messagebox.showerror("錯誤", "請選擇有效的範例檔案")
            return

        target_files = resolve_effective_source_files(cfg)
        target_files = [f for f in target_files if os.path.abspath(f) != os.path.abspath(cfg["sample_file"])]
        if not target_files:
            messagebox.showinfo("預覽", "找不到任何目標檔案。")
            return

        try:
            sample_wb = openpyxl.load_workbook(cfg["sample_file"], read_only=True)
            sample_ws = resolve_single_sheet_openpyxl(sample_wb, cfg["sample_sheet"])
            sample_sheet_name = sample_ws.title
            sample_wb.close()
        except Exception as e:
            messagebox.showerror("讀取範例失敗", str(e))
            return

        preserve_tokens = [t.strip() for t in cfg["preserve"].split(",") if t.strip()]

        rows = []
        for target_path in target_files:
            fname = os.path.basename(target_path)
            target_wb = None
            try:
                target_wb = openpyxl.load_workbook(target_path, read_only=True, data_only=True)
                target_ws = resolve_single_sheet_openpyxl(target_wb, cfg["target_sheet"])
                target_sheet_name = target_ws.title
                preview_bits = []
                for token in preserve_tokens:
                    try:
                        if ":" in token:
                            preview_bits.append(f"{token}=(範圍)")
                        else:
                            preview_bits.append(f"{token}={target_ws[token].value!r}")
                    except Exception as e:
                        preview_bits.append(f"{token}=讀取失敗:{e}")
                rows.append((
                    fname, f"{sample_sheet_name} -> {target_sheet_name}",
                    "整張取代", "; ".join(preview_bits) if preview_bits else "(不保留任何儲存格)"
                ))
            except Exception as e:
                rows.append((fname, "-", "失敗", f"找不到工作表或讀取失敗: {e}"))
            finally:
                if target_wb is not None:
                    target_wb.close()

        show_table_dialog(
            self, f"預覽：將取代 {len(target_files)} 個檔案的工作表",
            columns=("檔案", "工作表(範例->目標)", "動作", "將保留的儲存格(取代前的目標值)"),
            rows=rows, col_widths=(160, 160, 70, 320),
        )

    def on_run(self):
        cfg = self.collect_config()
        sample_ok = os.path.isfile(cfg["sample_file"])
        self.sample_label.config(foreground="#000000" if sample_ok else "#cc3333")
        if not sample_ok:
            messagebox.showerror("錯誤", "請選擇有效的範例檔案")
            return
        if cfg["output_mode"] == "new" and not cfg["output_folder"]:
            messagebox.showerror("錯誤", "請選擇輸出資料夾，或改選「覆寫原始檔案」")
            return
        target_files = resolve_effective_source_files(cfg)
        if not target_files:
            messagebox.showerror("錯誤", "找不到任何目標檔案，請先新增檔案或填寫來源資料夾")
            return
        sample_disp = self._sheet_display(cfg["sample_sheet"]) or "第一個工作表"
        target_disp = self._sheet_display(cfg["target_sheet"]) or "第一個工作表"
        output_disp = "另存為新檔" if cfg["output_mode"] == "new" else "覆寫原始檔案"
        summary = (
            f"範例工作表：{sample_disp}\n"
            f"目標工作表：{target_disp}\n"
            f"目標檔案數量：{len(target_files)} 個\n"
            f"輸出方式：{output_disp}\n"
            f"保留儲存格：{cfg['preserve'] or '(無)'}"
        )
        if not messagebox.askyesno(
            "確認執行",
            summary + "\n\n這個動作會把目標檔案指定的工作表「整張」換成範例檔案的內容（含格式、合併儲存格），\n"
                       "只有保留儲存格會維持目標原本的值，其餘全部覆蓋，確定要繼續嗎？"
        ):
            return
        self.cancel_flag.clear()
        self.close_preview_excel()
        set_status(f"執行中：複製工作表（{len(target_files)} 個檔案）...")
        self.run_btn.state(["disabled"])
        self.cancel_btn.state(["!disabled"])
        run_in_thread(lambda: self.worker(cfg), on_done=lambda: self.after(0, self._finish_run_wrapper))

    def _finish_run_wrapper(self):
        self.cancel_btn.state(["disabled"])
        self.run_btn.state(["!disabled"])

    def worker(self, cfg):
        log = self.log_box.log
        sample_path = cfg["sample_file"]
        sample_sheet_ref = cfg["sample_sheet"]
        target_sheet_ref = cfg["target_sheet"]
        preserve_tokens = [t.strip() for t in cfg["preserve"].split(",") if t.strip()]
        output_mode = cfg["output_mode"]
        out_folder = cfg["output_folder"]
        suffix = cfg["suffix"]

        target_files = resolve_effective_source_files(cfg)
        target_files = [f for f in target_files if os.path.abspath(f) != os.path.abspath(sample_path)]
        if not target_files:
            log("找不到任何目標檔案。")
            return
        log(f"範例檔：{os.path.basename(sample_path)}")
        log(f"找到 {len(target_files)} 個目標檔案")

        if output_mode == "new":
            os.makedirs(out_folder, exist_ok=True)

        if pythoncom:
            pythoncom.CoInitialize()
        app = create_excel_app(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        success, fail = 0, 0
        try:
            sample_wb = app.books.open(sample_path, update_links=False, read_only=True)
            for i, target_path in enumerate(target_files, start=1):
                if self.cancel_flag.is_set():
                    log(f"使用者已取消，停止於第 {i} 個檔案之前")
                    break
                filename = os.path.basename(target_path)
                schedule_ui(self._set_progress, i, len(target_files), filename)
                log(f"處理中：{filename}")
                target_wb = None
                try:
                    target_wb = app.books.open(target_path, update_links=False)
                    preserved, failed = apply_sheet_replace(
                        sample_wb, target_wb, sample_sheet_ref, target_sheet_ref, preserve_tokens)
                    if preserved:
                        log("  已保留 " + ", ".join(t for t, _ in preserved))
                    if failed:
                        log(f"  ⚠ {len(failed)} 格無法寫回（可能是合併儲存格非錨點位置）："
                            + ", ".join(t for t, _ in failed))
                    if output_mode == "overwrite":
                        target_wb.save()
                        save_path = target_path
                    else:
                        base, ext = os.path.splitext(filename)
                        save_path = self._resolve_conflict(os.path.join(out_folder, f"{base}{suffix}{ext}"))
                        target_wb.save(save_path)
                    success += 1
                    log(f"✔ 成功：{filename} -> {os.path.basename(save_path)}")
                except Exception as e:
                    fail += 1
                    log(f"✘ 失敗：{filename}（{e}）")
                finally:
                    if target_wb is not None:
                        try:
                            target_wb.close()
                        except Exception:
                            pass
            sample_wb.close()
        except Exception as e:
            log(f"發生錯誤：{e}")
        finally:
            try:
                app.quit()
            except Exception:
                pass
            if pythoncom:
                pythoncom.CoUninitialize()

        log(f"\n完成！成功 {success} / {len(target_files)}，失敗 {fail}。")
        set_status(f"就緒（上次複製工作表：成功 {success}/{len(target_files)}）")
        schedule_ui(self._finish_run, success, fail)
# =================================================================
# TAB 3 - EXCEL TO PDF
# =================================================================
class PdfTab(ttk.Frame):
    KEY = "pdf"
    XL_TYPE_PDF = 0
    XL_QUALITY_STANDARD = 0

    def __init__(self, master, cfg):
        super().__init__(master, padding=12)
        self.cfg = cfg.get(self.KEY, {})
        self.file_list = list(self.cfg.get("file_list", []))

        main_split = ttk.Frame(self)
        main_split.pack(fill="both", expand=True)
        left = ttk.Frame(main_split)
        left.pack(side="left", fill="both", expand=True, padx=(0, 10))
        right = ttk.Frame(main_split, width=360)
        right.pack(side="left", fill="y")
        right.pack_propagate(False)

        list_frame = ttk.LabelFrame(left, text="目標 Excel 檔案清單（一次轉換多個）")
        list_frame.pack(fill="x", pady=(0, 8))

        btn_row = ttk.Frame(list_frame)
        btn_row.pack(anchor="w", padx=6, pady=4)
        ttk.Button(btn_row, text="新增檔案...", command=self._add_files).pack(side="left", padx=2)
        ttk.Button(btn_row, text="新增資料夾...", command=self._add_folder).pack(side="left", padx=2)
        ttk.Button(btn_row, text="移除選取項目", command=self._remove_selected_files).pack(side="left", padx=2)
        ttk.Button(btn_row, text="清空清單", command=self._clear_files).pack(side="left", padx=2)

        self.file_listbox = tk.Listbox(list_frame, selectmode="extended", height=5)
        self.file_listbox.pack(fill="x", padx=6, pady=4)
        for p in self.file_list:
            self.file_listbox.insert("end", p)
        self.file_listbox.bind("<Delete>", lambda e: self._remove_selected_files())
        self.file_count_label = ttk.Label(list_frame, text=f"已選取 {len(self.file_list)} 個檔案")
        self.file_count_label.pack(anchor="w", padx=6, pady=(0, 4))

        source_row = ttk.Frame(list_frame)
        source_row.pack(fill="x", padx=6, pady=(4, 6))
        ttk.Label(source_row, text="來源資料夾（Pipeline自動串接專用，執行當下才重新掃描；\n"
                                    "留空則使用上面的檔案清單，手動單獨使用本分頁時通常留空）：",
                  foreground="#888", justify="left").pack(anchor="w")
        row2 = ttk.Frame(list_frame)
        row2.pack(fill="x", padx=6, pady=(0, 6))
        self.source_entry = ttk.Entry(row2, width=50)
        self.source_entry.insert(0, self.cfg.get("source_folder", ""))
        self.source_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(row2, text="瀏覽...", command=lambda: pick_folder(self.source_entry)).pack(side="left")

        out_frame = ttk.LabelFrame(left, text="輸出設定")
        out_frame.pack(fill="x", pady=(0, 8))
        out_row = ttk.Frame(out_frame)
        out_row.pack(fill="x", padx=6, pady=6)
        ttk.Label(out_row, text="PDF 輸出資料夾：").pack(side="left")
        self.output_entry = ttk.Entry(out_row, width=36)
        self.output_entry.insert(0, self.cfg.get("output_folder", ""))
        self.output_entry.pack(side="left", padx=4, fill="x", expand=True)
        ttk.Button(out_row, text="瀏覽...", command=lambda: pick_folder(self.output_entry)).pack(side="left")
        ttk.Label(
            out_frame, text="（留空時，每個檔案轉出的 PDF 會放在它自己所在的資料夾；使用 Pipeline 工作\n"
                            "資料夾時，執行當下會自動換成「03_PDF」子資料夾，這裡填的值不受影響）",
            foreground="#888", justify="left"
        ).pack(anchor="w", padx=6, pady=(0, 6))

        # ---- 進階：要合併進 PDF 的工作表（預設收合，預設行為＝全部工作表）----
        sheet_section = CollapsibleSection(left, "進階：指定要合併進 PDF 的工作表（預設全部工作表）", expanded=False)
        sheet_section.pack(fill="x", pady=(0, 8))
        self.sheet_mode = tk.StringVar(value=self.cfg.get("sheet_mode", "all"))
        ttk.Radiobutton(sheet_section.body, text="全部工作表（原本行為，不特別選取，整份匯出）",
                         variable=self.sheet_mode, value="all", command=lambda: self._refresh_sheet_mode()
                         ).pack(anchor="w")
        ttk.Radiobutton(sheet_section.body, text="指定（可填一個或多個，逗號分隔；名稱或索引皆可，索引0起算；留空＝第一個）",
                         variable=self.sheet_mode, value="specific", command=lambda: self._refresh_sheet_mode()
                         ).pack(anchor="w")
        spec_row = ttk.Frame(sheet_section.body)
        spec_row.pack(anchor="w", fill="x", pady=(4, 0))
        ttk.Label(spec_row, text="工作表名稱或索引清單：").pack(side="left")
        self.sheet_values = tk.StringVar(value=self.cfg.get("sheet_spec", self.cfg.get("sheet_values", "")))
        self.sheet_values_entry = ttk.Entry(spec_row, textvariable=self.sheet_values, width=30)
        self.sheet_values_entry.pack(side="left", padx=4)
        self._refresh_sheet_mode()

        # ---- 執行 / 進度 / log（固定在右側，設定不管多長都看得到）----
        ttk.Label(right, text="執行", font=("TkDefaultFont", 10, "bold")).pack(anchor="w")
        btn_row = ttk.Frame(right)
        btn_row.pack(anchor="w", pady=(4, 6))
        self.run_btn = ttk.Button(btn_row, text="開始轉換", command=self.on_run)
        self.run_btn.pack(side="left")
        if win32 is None:
            self.run_btn.state(["disabled"])
            ttk.Label(right, text="未安裝 pywin32，請先 pip install pywin32",
                      foreground="red", wraplength=340).pack(anchor="w")

        self.log = LogBox(right)
        self.log.pack(fill="both", expand=True, pady=(6, 0))

    def _refresh_sheet_mode(self):
        state = "normal" if self.sheet_mode.get() == "specific" else "disabled"
        self.sheet_values_entry.config(state=state)

    # ---- 目標 Excel 檔案清單 ----
    def _add_files(self):
        paths = filedialog.askopenfilenames(
            title="選擇 Excel 檔案", filetypes=[("Excel 檔案", "*.xlsx;*.xlsm;*.xls")])
        for p in paths:
            if p not in self.file_list:
                self.file_list.append(p)
                self.file_listbox.insert("end", p)
        self._update_file_count()

    def _add_folder(self):
        folder = filedialog.askdirectory(title="選擇資料夾")
        if not folder:
            return
        added = 0
        for f in glob_excel_files(folder):
            if f not in self.file_list:
                self.file_list.append(f)
                self.file_listbox.insert("end", f)
                added += 1
        self._update_file_count()
        if added == 0:
            messagebox.showinfo("提示", "此資料夾內沒有找到新的 Excel 檔案")

    def _remove_selected_files(self):
        selected = list(self.file_listbox.curselection())
        for idx in reversed(selected):
            path = self.file_listbox.get(idx)
            self.file_listbox.delete(idx)
            if path in self.file_list:
                self.file_list.remove(path)
        self._update_file_count()

    def _clear_files(self):
        self.file_listbox.delete(0, "end")
        self.file_list.clear()
        self._update_file_count()

    def _update_file_count(self):
        self.file_count_label.config(text=f"已選取 {len(self.file_list)} 個檔案")

    def collect_config(self):
        return {
            "file_list": list(self.file_list),
            "source_folder": self.source_entry.get().strip(),
            "output_folder": self.output_entry.get().strip(),
            "sheet_mode": self.sheet_mode.get(),
            "sheet_spec": self.sheet_values.get().strip(),
        }

    def on_run(self):
        cfg = self.collect_config()
        target_files = resolve_effective_source_files(cfg)
        if not target_files:
            messagebox.showerror("錯誤", "請先在上方新增要轉檔的 Excel 檔案，或填寫來源資料夾")
            return
        output_disp = cfg["output_folder"] or "（各自輸出到來源檔案所在的資料夾）"
        sheet_disp = "全部工作表" if cfg["sheet_mode"] == "all" else (cfg["sheet_spec"] or "第一個工作表")
        summary = (
            f"目標檔案數量：{len(target_files)} 個\n"
            f"輸出資料夾：{output_disp}\n"
            f"要合併的工作表：{sheet_disp}"
        )
        if not messagebox.askyesno("確認執行", summary + "\n\n確定要開始轉檔嗎？"):
            return
        set_status(f"執行中：Excel 轉 PDF（{len(target_files)} 個檔案）...")
        self.run_btn.state(["disabled"])
        run_in_thread(lambda: self.worker(cfg), on_done=lambda: self.after(0, lambda: self.run_btn.state(["!disabled"])))

    def worker(self, cfg):
        log = self.log.log
        output_folder_cfg = cfg["output_folder"].strip()

        mode = cfg["sheet_mode"]
        sheet_spec = cfg.get("sheet_spec", cfg.get("sheet_values", ""))
        sheet_tokens = [v.strip() for v in sheet_spec.split(",") if v.strip()] if mode == "specific" else []

        # Pipeline 會明確傳入本次產出的檔案；單獨使用本分頁時，
        # 則用檔案清單/來源資料夾解析出這次要處理的檔案。
        excel_files = cfg.get("excel_files")
        if excel_files is None:
            excel_files = resolve_effective_source_files(cfg)
        else:
            excel_files = [f for f in excel_files if os.path.isfile(f)]
        if not excel_files:
            log("找不到任何 Excel 檔案。")
            return
        log(f"共找到 {len(excel_files)} 個 Excel 檔案，開始轉換...")
        if output_folder_cfg:
            output_folder = os.path.abspath(output_folder_cfg)
            os.makedirs(output_folder, exist_ok=True)
            log(f"輸出資料夾：{output_folder}")
        else:
            output_folder = None
            log("未指定輸出資料夾，每個檔案的 PDF 將輸出到它自己所在的資料夾。")

        if pythoncom:
            pythoncom.CoInitialize()
        # DispatchEx 使用 late binding，不依賴 pywin32 的 gen_py 快取。
        # 可避免 CLSIDToPackageMap 等快取損毀造成 Excel 根本無法啟動。
        try:
            excel = win32.DispatchEx("Excel.Application")
        except Exception as e:
            log(f"無法啟動 Microsoft Excel：{e}")
            if pythoncom:
                pythoncom.CoUninitialize()
            return
        excel.Visible = False
        excel.DisplayAlerts = False

        success = 0
        fail_list = []
        try:
            for file_path in excel_files:
                file_name = os.path.basename(file_path)
                base_name = os.path.splitext(file_name)[0]
                this_output_folder = output_folder or os.path.dirname(os.path.abspath(file_path))
                os.makedirs(this_output_folder, exist_ok=True)
                requested_pdf_path = os.path.join(this_output_folder, base_name + ".pdf")
                pdf_path = unique_output_path(requested_pdf_path)
                if pdf_path != requested_pdf_path:
                    log(f"  輸出檔已存在，改用不覆寫名稱：{os.path.basename(pdf_path)}")
                log(f"轉換中: {file_name} -> {os.path.basename(pdf_path)}")
                workbook = None
                try:
                    workbook = excel.Workbooks.Open(file_path, ReadOnly=True)
                    if mode == "specific" and sheet_tokens:
                        try:
                            resolved_names = []
                            for tok in sheet_tokens:
                                try:
                                    idx0 = int(tok)  # 本工具全域統一 0 起算
                                    ws = workbook.Worksheets(idx0 + 1)  # COM 是 1 起算，這裡+1轉換
                                except ValueError:
                                    ws = workbook.Worksheets(tok)
                                resolved_names.append(ws.Name)
                            workbook.Worksheets(resolved_names).Select()
                        except Exception as e:
                            raise ValueError(f"指定的工作表在此檔案中找不到：{e}") from e
                    workbook.ExportAsFixedFormat(
                        Type=self.XL_TYPE_PDF,
                        Filename=pdf_path,
                        Quality=self.XL_QUALITY_STANDARD,
                        IncludeDocProperties=True,
                        IgnorePrintAreas=False,
                        OpenAfterPublish=False,
                    )
                    success += 1
                except Exception as e:
                    log(f"  轉換失敗: {e}")
                    fail_list.append(file_name)
                finally:
                    if workbook is not None:
                        workbook.Close(SaveChanges=False)
        finally:
            excel.Quit()
            if pythoncom:
                pythoncom.CoUninitialize()

        log(f"\n完成！成功轉換 {success} / {len(excel_files)} 個檔案。")
        if fail_list:
            log("以下檔案轉換失敗：")
            for name in fail_list:
                log(f"  - {name}")
        log(f"PDF 輸出位置: {output_folder or '（各自輸出到來源檔案所在的資料夾）'}")
        set_status(f"就緒（上次轉PDF：成功 {success}/{len(excel_files)}）")


# =================================================================
# TAB 4 - PDF 蓋印章（可縮放/平移預覽，支援一次蓋多個印章）
# =================================================================
class StampTab(ttk.Frame):
    KEY = "stamp"
    PREVIEW_DEFAULT_W = 560
    PREVIEW_DEFAULT_H = 720

    ZOOM_STEP = 1.15
    ZOOM_MIN = 0.1
    ZOOM_MAX = 20.0
    HANDLE_HALF = 5  # 角點控制點的半邊長（畫布像素）

    def __init__(self, master, cfg):
        super().__init__(master, padding=12)
        self.cfg = cfg.get(self.KEY, {})
        self.file_list = list(self.cfg.get("file_list", []))

        # 左右分欄跟其他分頁一致：左邊設定、右邊預覽/log。捲動已經由外層的
        # ScrollableTabHost（每個分頁共用）統一處理，這裡不用再自己包一層，
        # 不然兩層捲動容器疊在一起，畫面反而會被夾住、跑版。
        left = ttk.Frame(self)
        left.pack(side="left", fill="y", padx=(0, 10))

        right = ttk.Frame(self)
        right.pack(side="left", fill="both", expand=True)

        # ---- 目標 PDF 清單（手動挑選，可一次蓋多個；跟複製工作表分頁一致的操作方式）----
        row = 0
        list_frame = ttk.LabelFrame(left, text="目標 PDF 清單（一次蓋多個）")
        list_frame.grid(row=row, column=0, columnspan=2, sticky="we", pady=(0, 8))
        row += 1
        btn_row = ttk.Frame(list_frame)
        btn_row.pack(anchor="w", padx=6, pady=4)
        ttk.Button(btn_row, text="新增檔案...", command=self._add_files).pack(side="left", padx=2)
        ttk.Button(btn_row, text="新增資料夾...", command=self._add_folder).pack(side="left", padx=2)
        ttk.Button(btn_row, text="移除選取項目", command=self._remove_selected_files).pack(side="left", padx=2)
        ttk.Button(btn_row, text="清空清單", command=self._clear_files).pack(side="left", padx=2)

        self.file_listbox = tk.Listbox(list_frame, selectmode="extended", height=5)
        self.file_listbox.pack(fill="x", padx=6, pady=4)
        for p in self.file_list:
            self.file_listbox.insert("end", p)
        self.file_listbox.bind("<Delete>", lambda e: self._remove_selected_files())
        self.file_count_label = ttk.Label(list_frame, text=f"已選取 {len(self.file_list)} 個檔案")
        self.file_count_label.pack(anchor="w", padx=6, pady=(0, 4))

        source_row = ttk.Frame(list_frame)
        source_row.pack(fill="x", padx=6, pady=(4, 6))
        ttk.Label(source_row, text="來源資料夾（Pipeline自動串接專用，執行當下才重新掃描；\n"
                                    "留空則使用上面的檔案清單，手動單獨使用本分頁時通常留空）：",
                  foreground="#888", justify="left").pack(anchor="w")
        row2 = ttk.Frame(list_frame)
        row2.pack(fill="x", padx=6, pady=(0, 6))
        self.source_folder_entry = ttk.Entry(row2, width=38)
        self.source_folder_entry.insert(0, self.cfg.get("source_folder", ""))
        self.source_folder_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(row2, text="瀏覽...", command=self.on_pick_source_folder).pack(side="left")

        ttk.Label(left, text="印章清單（可新增多個印章，各自獨立設定位置）：").grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(4, 0))
        row += 1
        self.stamp_listbox = tk.Listbox(left, height=4, exportselection=False)
        self.stamp_listbox.grid(row=row, column=0, columnspan=2, sticky="we")
        self.stamp_listbox.bind("<<ListboxSelect>>", self._on_stamp_selected)
        self.stamp_listbox.bind("<Delete>", lambda e: self._remove_selected_stamp())
        row += 1
        stamp_btn_row = ttk.Frame(left)
        stamp_btn_row.grid(row=row, column=0, columnspan=2, sticky="w", pady=(2, 0))
        row += 1
        ttk.Button(stamp_btn_row, text="新增印章...", command=self._add_stamp).pack(side="left", padx=2)
        ttk.Button(stamp_btn_row, text="編輯選取印章...", command=self._edit_selected_stamp).pack(side="left", padx=2)
        ttk.Button(stamp_btn_row, text="移除選取印章", command=self._remove_selected_stamp).pack(side="left", padx=2)
        ttk.Button(stamp_btn_row, text="上移", command=lambda: self._move_stamp(-1)).pack(side="left", padx=2)
        ttk.Button(stamp_btn_row, text="下移", command=lambda: self._move_stamp(1)).pack(side="left", padx=2)
        ttk.Label(
            left, text="清單順序＝圖層順序：愈上面的印章疊在愈上層（畫面上看起來蓋在最上面）。\n"
                       "位置重疊時，用「上移/下移」調整誰蓋在誰上面。",
            foreground="#888", wraplength=280, justify="left"
        ).grid(row=row, column=0, columnspan=2, sticky="w", pady=(2, 0))
        row += 1

        # 舊版設定檔（單一印章）自動搬進新的印章清單，確保升級後不會遺失原本設定
        self.stamps = self.cfg.get("stamps")
        if self.stamps is None:
            self.stamps = []
            old_image = self.cfg.get("stamp_image")
            if old_image:
                self.stamps.append({
                    "name": "",
                    "image": old_image,
                    "custom_rect": self.cfg.get("custom_rect"),
                    "rect_templates": self.cfg.get("rect_templates", {}),
                })
        self._refresh_stamp_listbox()
        if self.stamps:
            self.stamp_listbox.selection_set(0)

        ttk.Label(left, text="預覽用 PDF（用來拖曳定位；可從清單挑，或直接瀏覽任一份 PDF 當畫面參考）：").grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(8, 0))
        row += 1
        self.preview_choice = ttk.Combobox(left, width=30, state="readonly")
        self.preview_choice.grid(row=row, column=0, sticky="we")
        self.preview_choice.bind("<<ComboboxSelected>>", lambda e: self.on_select_preview_pdf())
        ttk.Button(left, text="重新整理清單", command=self.refresh_pdf_list).grid(row=row, column=1)
        row += 1
        ttk.Button(left, text="瀏覽任一份 PDF...", command=self._browse_preview_pdf).grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(2, 0))
        row += 1
        ttk.Label(
            left, text="（用 Pipeline 自動化、目標清單一開始還是空的時候，可以先用這顆按鈕挑一份\n"
                       "現成的 PDF 練習定位方框，不影響實際要蓋章的目標清單）",
            foreground="#888", justify="left"
        ).grid(row=row, column=0, columnspan=2, sticky="w")
        row += 1

        self.stamp_all_pages = tk.BooleanVar(value=self.cfg.get("stamp_all_pages", False))
        ttk.Checkbutton(left, text="每一頁都蓋章（否則只蓋第1頁）",
                         variable=self.stamp_all_pages).grid(row=row, column=0, columnspan=2, sticky="w", pady=(8, 0))
        row += 1

        self.flatten = tk.BooleanVar(value=self.cfg.get("flatten_annotations", True))
        ttk.Checkbutton(left, text="蓋完後展平所有註解",
                         variable=self.flatten).grid(row=row, column=0, columnspan=2, sticky="w")
        row += 1

        ttk.Label(left, text="目前印章方框（PDF points, 原點左上角，套用於清單中選取的印章）：").grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(10, 0))
        row += 1
        self.rect_label = ttk.Label(left, text="尚未設定，請先在清單新增/選取印章，再到右方預覽圖拖曳畫出方框",
                                     foreground="#888")
        self.rect_label.grid(row=row, column=0, columnspan=2, sticky="w")
        row += 1

        ttk.Label(
            left,
            text="清單選取印章：可在空白處拖曳畫出/取代方框，並可拖曳角點縮放、框內移動\n"
                 "直接點預覽圖上的印章：只能拖曳角點縮放、框內移動（空白處拖曳不會生效）\n"
                 "在預覽圖按 Delete：清掉目前選取印章「這個位置」（清單本身不會被刪除）\n"
                 "中鍵拖曳：平移畫面　｜　滾輪：上下捲動　｜　Ctrl+滾輪：以游標為中心縮放",
            foreground="#888", wraplength=280, justify="left"
        ).grid(row=row, column=0, columnspan=2, sticky="w", pady=(10, 0))
        row += 1
        ttk.Button(left, text="重置縮放（適合視窗）", command=self.reset_zoom).grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(2, 0))
        row += 1

        tmpl_frame = ttk.LabelFrame(left, text="方框範本庫（依頁面尺寸自動套用，屬於清單中選取的印章）")
        tmpl_frame.grid(row=row, column=0, columnspan=2, sticky="we", pady=(10, 4))
        row += 1

        self.page_size_label = ttk.Label(tmpl_frame, text="目前頁面尺寸：(尚未載入預覽)", foreground="#555")
        self.page_size_label.pack(anchor="w", padx=4, pady=(4, 2))

        self.tmpl_list = tk.Listbox(tmpl_frame, height=4, exportselection=False)
        self.tmpl_list.pack(fill="x", padx=4, pady=2)
        self.tmpl_list.bind("<<ListboxSelect>>", self.on_template_select)

        tmpl_btns = ttk.Frame(tmpl_frame)
        tmpl_btns.pack(fill="x", padx=4, pady=(0, 4))
        ttk.Button(tmpl_btns, text="為目前頁面尺寸存範本",
                   command=self.save_current_as_template).pack(side="left", padx=2)
        ttk.Button(tmpl_btns, text="刪除選取範本",
                   command=self.delete_selected_template).pack(side="left", padx=2)
        self.refresh_template_list()

        backup_frame = ttk.Frame(left)
        backup_frame.grid(row=row, column=0, columnspan=2, sticky="w", pady=(4, 0))
        row += 1
        self.backup_enabled = tk.BooleanVar(value=self.cfg.get("backup_enabled", True))
        ttk.Checkbutton(backup_frame, text="蓋章前自動備份原始 PDF（各自存到所在資料夾的 _backup/ 子資料夾）",
                         variable=self.backup_enabled).pack(anchor="w")

        btn_row = ttk.Frame(left)
        btn_row.grid(row=row, column=0, columnspan=2, pady=10, sticky="w")
        row += 1
        self.run_btn = ttk.Button(btn_row, text="批次蓋章", command=self.on_run)
        self.run_btn.pack(side="left")
        if fitz is None:
            self.run_btn.state(["disabled"])
            ttk.Label(left, text="未安裝 PyMuPDF，請先 pip install pymupdf",
                      foreground="red", wraplength=220).grid(row=row, column=0, columnspan=2, sticky="w")
            row += 1
        if Image is None:
            ttk.Label(left, text="未安裝 Pillow，預覽功能無法使用，請先 pip install pillow",
                      foreground="red", wraplength=220).grid(row=row, column=0, columnspan=2, sticky="w")
            row += 1

        # --- right: 可縮放/平移的預覽畫布 ---
        self.canvas = tk.Canvas(right, width=self.PREVIEW_DEFAULT_W, height=self.PREVIEW_DEFAULT_H,
                                 bg="#222", highlightthickness=1, highlightbackground="#555")
        self.canvas.pack(fill="both", expand=True)

        # 左鍵拖曳：角點=調整大小、框內=整個移動、還沒方框時空白處=畫出方框（維持原本行為）
        self.canvas.bind("<ButtonPress-1>", self.on_mouse_down)
        self.canvas.bind("<B1-Motion>", self.on_mouse_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_mouse_up)
        self.canvas.bind("<Motion>", self.on_mouse_motion)
        self.canvas.bind("<Delete>", self.on_canvas_delete_key)
        # 中鍵拖曳：平移畫面
        self.canvas.bind("<ButtonPress-2>", lambda e: self.canvas.scan_mark(e.x, e.y))
        self.canvas.bind("<B2-Motion>", lambda e: self.canvas.scan_dragto(e.x, e.y, gain=1))
        # 滾輪：上下捲動；Ctrl+滾輪：以游標為中心縮放（Windows/macOS 用 delta，Linux 用 Button-4/5）
        self.canvas.bind("<MouseWheel>", self.on_mouse_wheel)
        self.canvas.bind("<Control-MouseWheel>", self.on_ctrl_mouse_wheel)
        self.canvas.bind("<Button-4>", self.on_mouse_wheel)
        self.canvas.bind("<Button-5>", self.on_mouse_wheel)
        self.canvas.bind("<Control-Button-4>", self.on_ctrl_mouse_wheel)
        self.canvas.bind("<Control-Button-5>", self.on_ctrl_mouse_wheel)
        self.canvas.bind("<Configure>", self.on_canvas_resize)

        self.log = LogBox(right)
        self.log.pack(fill="x", pady=(6, 0))

        self._page_doc_path = None
        self._page_size_pt = None  # (width, height) in points
        self._page_photo = None
        self._page_image_id = None
        self._view_scale = 1.0      # 目前「points -> 畫布像素」的縮放倍率
        self._user_zoomed = False   # 使用者是否手動縮放過（true 時視窗縮放不會自動蓋掉）
        self._resize_after_id = None
        self._drag_start = None
        self._drag_rect_id = None    # 拖曳畫方框過程中的暫時性外框（放開滑鼠後會被正式方框取代）
        self._resize_handle = None   # 目前正在拖曳哪個角點（tl/tr/bl/br），沒有拖曳時是 None
        self._move_start = None      # 拖曳「方框內部」整個平移時的起點資訊 (cx, cy, 原始rect)
        self._canvas_override_index = None  # 直接在預覽圖點選（非清單選取）的印章索引，只能移動/縮放
        self._rect_item_ids = []     # 目前畫在 canvas 上的所有方框外框 item id
        self._stamp_image_items = []  # 目前畫在 canvas 上的所有印章預覽 image item id
        self._stamp_photos = []       # 保留 PhotoImage 參照，避免被回收
        self._stamp_pil_cache = {}    # {image_path: PIL.Image}，同一張印章圖片不用重複讀取

        self.refresh_pdf_list()

    # ---- 目標 PDF 清單 ----
    def _add_files(self):
        paths = filedialog.askopenfilenames(title="選擇 PDF 檔案", filetypes=[("PDF 檔案", "*.pdf")])
        for p in paths:
            if p not in self.file_list:
                self.file_list.append(p)
                self.file_listbox.insert("end", p)
        self._update_file_count()
        self.refresh_pdf_list()

    def _add_folder(self):
        folder = filedialog.askdirectory(title="選擇資料夾")
        if not folder:
            return
        added = 0
        for f in glob_pdf_files(folder):
            if f not in self.file_list:
                self.file_list.append(f)
                self.file_listbox.insert("end", f)
                added += 1
        self._update_file_count()
        self.refresh_pdf_list()
        if added == 0:
            messagebox.showinfo("提示", "此資料夾內沒有找到新的 PDF 檔案")

    def _remove_selected_files(self):
        selected = list(self.file_listbox.curselection())
        for idx in reversed(selected):
            path = self.file_listbox.get(idx)
            self.file_listbox.delete(idx)
            if path in self.file_list:
                self.file_list.remove(path)
        self._update_file_count()
        self.refresh_pdf_list()

    def _clear_files(self):
        self.file_listbox.delete(0, "end")
        self.file_list.clear()
        self._update_file_count()
        self.refresh_pdf_list()

    def _update_file_count(self):
        self.file_count_label.config(text=f"已選取 {len(self.file_list)} 個檔案")

    # ---- 印章清單（可蓋多個印章）----
    def _describe_stamp(self, stamp):
        name = stamp.get("name") or os.path.basename(stamp.get("image", "") or "") or "(未命名印章)"
        rect = stamp.get("custom_rect")
        n_tmpl = len(stamp.get("rect_templates") or {})
        rect_disp = f"({rect[0]:.0f},{rect[1]:.0f})-({rect[2]:.0f},{rect[3]:.0f})" if rect else "（尚未放置）"
        extra = f"，另有 {n_tmpl} 個尺寸範本" if n_tmpl else ""
        return f"{name}  {rect_disp}{extra}"

    def _refresh_stamp_listbox(self):
        self.stamp_listbox.delete(0, "end")
        for s in self.stamps:
            self.stamp_listbox.insert("end", self._describe_stamp(s))

    def _selected_stamp_index(self):
        sel = self.stamp_listbox.curselection()
        return sel[0] if sel else None

    def _selected_stamp(self):
        idx = self._selected_stamp_index()
        return self.stamps[idx] if idx is not None else None

    def _active_stamp_index(self):
        """目前「作用中可編輯」的印章索引：直接在預覽圖點選過的印章優先，
        沒有的話退回清單目前選取的印章。"""
        if self._canvas_override_index is not None and 0 <= self._canvas_override_index < len(self.stamps):
            return self._canvas_override_index
        return self._selected_stamp_index()

    def _active_stamp(self):
        idx = self._active_stamp_index()
        return self.stamps[idx] if idx is not None else None

    def _active_has_full_permission(self):
        """True代表這次的作用中選取來自清單（可以在空白處拖曳整個重畫方框）；
        False代表是直接在預覽圖上點選其他印章切換過來的（只能移動/縮放，不能整個重畫）。"""
        return self._canvas_override_index is None

    def _hit_test_stamp_rect(self, cx, cy, exclude_index=None):
        """依清單順序（＝圖層由上到下）找出滑鼠點擊位置落在哪個印章的方框內，
        找不到回傳 None。清單愈上面的印章視覺上疊在愈上層，優先命中。"""
        for i, stamp in enumerate(self.stamps):
            if i == exclude_index:
                continue
            rect = stamp.get("custom_rect")
            if rect and self._point_in_canvas_rect(cx, cy, rect):
                return i
        return None

    def _add_stamp(self):
        self._open_stamp_dialog()

    def _edit_selected_stamp(self):
        idx = self._selected_stamp_index()
        if idx is None:
            messagebox.showinfo("提示", "請先在印章清單中選取一個印章")
            return
        self._open_stamp_dialog(index=idx)

    def _remove_selected_stamp(self):
        idx = self._selected_stamp_index()
        if idx is None:
            return
        del self.stamps[idx]
        self._canvas_override_index = None
        self._refresh_stamp_listbox()
        self._redraw_full()

    def _move_stamp(self, delta):
        idx = self._selected_stamp_index()
        if idx is None:
            messagebox.showinfo("提示", "請先在印章清單中選取一個印章")
            return
        new_idx = idx + delta
        if new_idx < 0 or new_idx >= len(self.stamps):
            return
        self.stamps[idx], self.stamps[new_idx] = self.stamps[new_idx], self.stamps[idx]
        self._canvas_override_index = None
        self._refresh_stamp_listbox()
        self.stamp_listbox.selection_clear(0, "end")
        self.stamp_listbox.selection_set(new_idx)
        self.stamp_listbox.see(new_idx)
        self._redraw_full()

    def _on_stamp_selected(self, event=None):
        self._canvas_override_index = None
        self.refresh_template_list()
        self._redraw_full()

    def _open_stamp_dialog(self, index=None):
        existing = self.stamps[index] if index is not None else None
        dlg = tk.Toplevel(self)
        dlg.title("編輯印章" if existing else "新增印章")
        dlg.transient(self)
        dlg.grab_set()

        ttk.Label(dlg, text="印章圖片：").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        image_entry = ttk.Entry(dlg, width=42)
        image_entry.grid(row=0, column=1, padx=4)
        if existing:
            image_entry.insert(0, existing.get("image", ""))
        ttk.Button(dlg, text="瀏覽...",
                   command=lambda: pick_file(image_entry, [("Images", "*.png *.jpg *.jpeg")])
                   ).grid(row=0, column=2, padx=4)

        ttk.Label(dlg, text="顯示名稱（可選，方便在清單裡辨識，例如「品管章」）：").grid(
            row=1, column=0, sticky="w", padx=6, pady=(0, 6))
        name_entry = ttk.Entry(dlg, width=42)
        name_entry.grid(row=1, column=1, columnspan=2, sticky="w", padx=4, pady=(0, 6))
        if existing:
            name_entry.insert(0, existing.get("name", ""))

        ttk.Label(
            dlg, text="按「確定」新增後，這個印章會自動被選取，接著到右邊預覽圖用左鍵拖曳\n"
                      "畫出這個印章要蓋的位置（每個印章的方框各自獨立，互不影響）。",
            foreground="#888", justify="left"
        ).grid(row=2, column=0, columnspan=3, sticky="w", padx=6, pady=(0, 6))

        def on_ok():
            image_path = image_entry.get().strip()
            if not image_path:
                messagebox.showwarning("提示", "請選擇印章圖片", parent=dlg)
                return
            stamp = {
                "name": name_entry.get().strip(),
                "image": image_path,
                "custom_rect": existing.get("custom_rect") if existing else None,
                "rect_templates": existing.get("rect_templates", {}) if existing else {},
            }
            nonlocal index
            if index is not None:
                self.stamps[index] = stamp
            else:
                self.stamps.append(stamp)
                index = len(self.stamps) - 1
            self._refresh_stamp_listbox()
            self.stamp_listbox.selection_clear(0, "end")
            self.stamp_listbox.selection_set(index)
            self._on_stamp_selected()
            dlg.destroy()

        btns = ttk.Frame(dlg)
        btns.grid(row=3, column=0, columnspan=3, pady=8)
        ttk.Button(btns, text="確定", command=on_ok).pack(side="left", padx=4)
        ttk.Button(btns, text="取消", command=dlg.destroy).pack(side="left", padx=4)

    def on_pick_source_folder(self):
        pick_folder(self.source_folder_entry)
        self.refresh_pdf_list()

    def refresh_pdf_list(self):
        files = resolve_effective_pdf_files(self.collect_config())
        self._preview_files = files
        names = [os.path.basename(f) for f in files]
        if len(names) != len(set(names)):
            # 有重複檔名（來自不同資料夾），附上資料夾路徑幫助辨識
            names = [f"{os.path.basename(f)}  ({os.path.dirname(f)})" for f in files]
        self.preview_choice["values"] = names
        if names:
            self.preview_choice.current(0)
            self.on_select_preview_pdf()
        else:
            self._page_doc_path = None
            self._page_size_pt = None
            self.canvas.delete("all")

    # ---- 方框範本庫（依頁面尺寸，屬於目前選取的印章）----
    @staticmethod
    def page_size_key(pw, ph):
        return f"{round(pw)}x{round(ph)}"

    def refresh_template_list(self):
        self.tmpl_list.delete(0, tk.END)
        stamp = self._selected_stamp()
        templates = stamp.get("rect_templates", {}) if stamp else {}
        for key, rect in templates.items():
            self.tmpl_list.insert(
                tk.END, f"{key} pt  ->  ({rect[0]:.0f},{rect[1]:.0f})-({rect[2]:.0f},{rect[3]:.0f})")
        self._tmpl_keys = list(templates.keys())

    def save_current_as_template(self):
        stamp = self._selected_stamp()
        if stamp is None:
            messagebox.showwarning("提示", "請先在印章清單中新增/選取一個印章。")
            return
        if self._page_size_pt is None:
            messagebox.showwarning("提示", "請先在下拉選單選一份 PDF 載入預覽。")
            return
        if not stamp.get("custom_rect"):
            messagebox.showwarning("提示", "請先在預覽圖上拖曳畫出這個印章的方框，再存成範本。")
            return
        key = self.page_size_key(*self._page_size_pt)
        stamp.setdefault("rect_templates", {})[key] = list(stamp["custom_rect"])
        self.refresh_template_list()
        self._refresh_stamp_listbox()
        messagebox.showinfo("已儲存", f"已將這個印章目前的方框存為「頁面尺寸 {key} pt」的範本，\n"
                                     "之後同尺寸的 PDF 蓋章時會自動套用。")

    def delete_selected_template(self):
        stamp = self._selected_stamp()
        if stamp is None:
            return
        sel = self.tmpl_list.curselection()
        if not sel:
            return
        key = self._tmpl_keys[sel[0]]
        del stamp["rect_templates"][key]
        self.refresh_template_list()
        self._refresh_stamp_listbox()

    def on_template_select(self, event=None):
        stamp = self._selected_stamp()
        if stamp is None:
            return
        sel = self.tmpl_list.curselection()
        if not sel:
            return
        key = self._tmpl_keys[sel[0]]
        stamp["custom_rect"] = list(stamp["rect_templates"][key])
        self._refresh_stamp_listbox()
        if self._page_size_pt:
            self._redraw_full()

    def lookup_template(self, stamp, pw, ph):
        """依頁面尺寸找這個印章對應的範本，找不到就回傳 None。"""
        return (stamp.get("rect_templates") or {}).get(self.page_size_key(pw, ph))

    # ---- 預覽：載入 PDF / 縮放 / 平移 / 疊圖 ----
    def on_select_preview_pdf(self):
        idx = self.preview_choice.current()
        files = getattr(self, "_preview_files", [])
        if idx < 0 or idx >= len(files):
            return
        pdf_path = files[idx]
        if os.path.isfile(pdf_path):
            self.load_pdf_preview(pdf_path)

    def _browse_preview_pdf(self):
        """獨立於「目標 PDF 清單」之外，隨便挑一份現成的 PDF 當預覽參考。
        適合用 Pipeline 自動化、目標清單一開始還是空的情況，先把印章位置設定好。"""
        path = filedialog.askopenfilename(title="選擇要拿來預覽的 PDF", filetypes=[("PDF 檔案", "*.pdf")])
        if not path:
            return
        self.preview_choice.set("")
        self.load_pdf_preview(path)

    def load_pdf_preview(self, pdf_path):
        if fitz is None or Image is None:
            return
        try:
            doc = fitz.open(pdf_path)
            page = doc[0]
            self._page_size_pt = (page.rect.width, page.rect.height)
            doc.close()
        except Exception as e:
            self.log.log(f"預覽讀取失敗：{e}")
            return

        self._page_doc_path = pdf_path
        self._user_zoomed = False
        self._view_scale = self._fit_scale_for_canvas()

        pw, ph = self._page_size_pt
        self.page_size_label.config(text=f"目前頁面尺寸：{pw:.0f} x {ph:.0f} pt")

        # 若目前選取的印章在這個頁面尺寸有存過範本，優先自動套用
        stamp = self._selected_stamp()
        if stamp is not None:
            matched = self.lookup_template(stamp, pw, ph)
            if matched:
                stamp["custom_rect"] = list(matched)
                self._refresh_stamp_listbox()

        self._redraw_full()

    def reset_zoom(self):
        if self._page_size_pt is None:
            return
        self._user_zoomed = False
        self._view_scale = self._fit_scale_for_canvas()
        self._redraw_full()

    def _fit_scale_for_canvas(self):
        if not self._page_size_pt:
            return 1.0
        pw, ph = self._page_size_pt
        cw = max(self.canvas.winfo_width(), 50)
        ch = max(self.canvas.winfo_height(), 50)
        return max(0.05, min(cw / pw, ch / ph))

    def _render_page_at(self, view_scale):
        doc = fitz.open(self._page_doc_path)
        page = doc[0]
        pix = page.get_pixmap(matrix=fitz.Matrix(view_scale, view_scale))
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        doc.close()
        return img

    def _redraw_full(self):
        """完整重繪：重新渲染頁面（縮放有變時才需要），並疊上所有印章的方框跟預覽圖。"""
        if self._page_doc_path is None or fitz is None or Image is None:
            return
        try:
            img = self._render_page_at(self._view_scale)
        except Exception as e:
            self.log.log(f"預覽渲染失敗：{e}")
            return
        self._page_photo = ImageTk.PhotoImage(img)
        self.canvas.delete("all")
        self._page_image_id = self.canvas.create_image(0, 0, anchor="nw", image=self._page_photo)
        self.canvas.config(scrollregion=(0, 0, img.width, img.height))
        self._rect_item_ids = []
        self._stamp_image_items = []
        self._draw_all_stamp_overlays()

    def _get_stamp_pil(self, image_path):
        if not image_path or not os.path.isfile(image_path):
            return None
        cached = self._stamp_pil_cache.get(image_path)
        if cached is not None:
            return cached
        try:
            img = Image.open(image_path).convert("RGBA")
            self._stamp_pil_cache[image_path] = img
            return img
        except Exception as e:
            self.log.log(f"印章圖片讀取失敗（{os.path.basename(image_path)}）：{e}")
            return None

    @staticmethod
    def _layer_draw_order(stamps_with_index):
        """清單愈上面＝圖層愈上層；實際畫圖/蓋章時要反過來畫，
        讓「清單上面的」最後畫、疊在最上層，畫面看起來才會跟清單順序一致。"""
        return list(reversed(stamps_with_index))

    def _handle_positions(self, rect_pt):
        """回傳方框 4 個角點在目前畫布座標系下的位置：{"tl":(x,y), "tr":..., "bl":..., "br":...}"""
        x0, y0, x1, y1 = rect_pt
        s = self._view_scale
        return {
            "tl": (x0 * s, y0 * s), "tr": (x1 * s, y0 * s),
            "bl": (x0 * s, y1 * s), "br": (x1 * s, y1 * s),
        }

    def _draw_all_stamp_overlays(self):
        """把清單裡每個印章都疊到預覽圖上：目前選取的印章用紅色實線方框標示（可拖曳調整），
        其餘印章用藍色虛線方框標示，讓你可以同時看到整份文件蓋滿印章後的樣子。"""
        for item_id in self._rect_item_ids:
            self.canvas.delete(item_id)
        for item_id in self._stamp_image_items:
            self.canvas.delete(item_id)
        self._rect_item_ids = []
        self._stamp_image_items = []
        self._stamp_photos = []

        if self._page_size_pt is None:
            return
        active_idx = self._active_stamp_index()
        s = self._view_scale

        for i, stamp in self._layer_draw_order(list(enumerate(self.stamps))):
            rect = stamp.get("custom_rect")
            if not rect:
                continue
            is_selected = (i == active_idx)

            pil_img = self._get_stamp_pil(stamp.get("image", ""))
            if pil_img is not None:
                try:
                    box_rect = self.compute_rect(rect, pil_img.width, pil_img.height)
                    disp_w = max(1, round((box_rect.x1 - box_rect.x0) * s))
                    disp_h = max(1, round((box_rect.y1 - box_rect.y0) * s))
                    resized = pil_img.resize((disp_w, disp_h), Image.LANCZOS)
                    photo = ImageTk.PhotoImage(resized)
                    self._stamp_photos.append(photo)
                    item_id = self.canvas.create_image(
                        box_rect.x0 * s, box_rect.y0 * s, anchor="nw", image=photo)
                    self._stamp_image_items.append(item_id)
                except Exception as e:
                    self.log.log(f"印章預覽疊圖失敗（{stamp.get('name') or i}）：{e}")

            x0, y0, x1, y1 = rect
            color = "#ff5555" if is_selected else "#5599ff"
            dash = (4, 2) if is_selected else (2, 3)
            rect_item = self.canvas.create_rectangle(
                x0 * s, y0 * s, x1 * s, y1 * s, outline=color, width=2, dash=dash)
            self._rect_item_ids.append(rect_item)

            if is_selected:
                # 只有目前選取的印章顯示角點控制點，可以直接拖曳角點微調方框大小，
                # 不用整個重新拖曳畫一次。
                for corner, (hx, hy) in self._handle_positions(rect).items():
                    handle_item = self.canvas.create_rectangle(
                        hx - self.HANDLE_HALF, hy - self.HANDLE_HALF,
                        hx + self.HANDLE_HALF, hy + self.HANDLE_HALF,
                        fill="#ffffff", outline="#ff5555", width=1,
                        tags=("handle", f"handle_{corner}"))
                    self._rect_item_ids.append(handle_item)

        list_idx = self._selected_stamp_index()
        if list_idx is not None and 0 <= list_idx < len(self.stamps):
            sel_rect = self.stamps[list_idx].get("custom_rect")
            if sel_rect:
                x0, y0, x1, y1 = sel_rect
                self.rect_label.config(
                    text=f"({x0:.0f}, {y0:.0f}) - ({x1:.0f}, {y1:.0f}) pt", foreground="black")
            else:
                self.rect_label.config(text="這個印章尚未放置，請在預覽圖拖曳畫出", foreground="#888")
        else:
            self.rect_label.config(text="請先在清單新增/選取印章，再到右方預覽圖拖曳畫出方框", foreground="#888")

    # ---- 縮放 / 平移 / 視窗大小變化 ----
    def on_mouse_wheel(self, event):
        if self._page_size_pt is None:
            return
        delta = getattr(event, "delta", 0)
        num = getattr(event, "num", None)
        if num == 4:
            direction = -1
        elif num == 5:
            direction = 1
        else:
            direction = -1 if delta > 0 else 1
        self.canvas.yview_scroll(direction * 2, "units")

    def on_ctrl_mouse_wheel(self, event):
        if self._page_size_pt is None or self._page_doc_path is None:
            return
        delta = getattr(event, "delta", 0)
        num = getattr(event, "num", None)
        if num == 4:
            zoom_in = True
        elif num == 5:
            zoom_in = False
        else:
            zoom_in = delta > 0
        factor = self.ZOOM_STEP if zoom_in else (1 / self.ZOOM_STEP)

        old_scale = self._view_scale
        pw, ph = self._page_size_pt
        max_scale = min(self.ZOOM_MAX, 4000 / max(pw, 1), 4000 / max(ph, 1))
        new_scale = max(self.ZOOM_MIN, min(old_scale * factor, max_scale))
        if abs(new_scale - old_scale) < 1e-6:
            return

        # 記住游標目前對應到「圖片座標」的哪個點，縮放完再把畫面捲回去讓那個點維持在游標下
        img_x = self.canvas.canvasx(event.x)
        img_y = self.canvas.canvasy(event.y)
        pt_x, pt_y = img_x / old_scale, img_y / old_scale

        self._user_zoomed = True
        self._view_scale = new_scale
        self._redraw_full()

        total_w = new_scale * pw
        total_h = new_scale * ph
        new_img_x, new_img_y = pt_x * new_scale, pt_y * new_scale
        frac_x = max(0.0, min(1.0, (new_img_x - event.x) / total_w)) if total_w > 0 else 0.0
        frac_y = max(0.0, min(1.0, (new_img_y - event.y) / total_h)) if total_h > 0 else 0.0
        self.canvas.xview_moveto(frac_x)
        self.canvas.yview_moveto(frac_y)

    def on_canvas_resize(self, event):
        if self._page_size_pt is None or self._user_zoomed:
            return
        if self._resize_after_id:
            self.after_cancel(self._resize_after_id)
        self._resize_after_id = self.after(120, self._apply_resize_fit)

    def _apply_resize_fit(self):
        self._resize_after_id = None
        if self._page_size_pt is None or self._user_zoomed:
            return
        new_fit = self._fit_scale_for_canvas()
        if abs(new_fit - self._view_scale) > 1e-6:
            self._view_scale = new_fit
            self._redraw_full()

    # ---- drag to define rect，或拖曳角點微調既有方框（座標一律換算成畫布座標，才不會受平移/捲動影響）----
    def _point_in_canvas_rect(self, cx, cy, rect_pt):
        x0, y0, x1, y1 = rect_pt
        s = self._view_scale
        cx0, cy0, cx1, cy1 = x0 * s, y0 * s, x1 * s, y1 * s
        cx0, cx1 = sorted((cx0, cx1))
        cy0, cy1 = sorted((cy0, cy1))
        return cx0 <= cx <= cx1 and cy0 <= cy <= cy1

    def _hit_test_handle(self, cx, cy):
        """檢查點擊位置是不是落在目前作用中印章的角點控制點上，是的話回傳角點名稱（tl/tr/bl/br）。"""
        for item in self.canvas.find_overlapping(cx - 2, cy - 2, cx + 2, cy + 2):
            for tag in self.canvas.gettags(item):
                if tag.startswith("handle_"):
                    return tag.split("_", 1)[1]
        return None

    def on_mouse_down(self, event):
        if self._page_size_pt is None:
            return
        self.canvas.focus_set()  # 讓 Delete 鍵可以在點擊/選取後直接作用於預覽區
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        active_idx = self._active_stamp_index()
        active_stamp = self.stamps[active_idx] if active_idx is not None else None

        # 1. 點到目前作用中印章的角點 -> 縮放
        if active_stamp is not None and active_stamp.get("custom_rect"):
            handle = self._hit_test_handle(cx, cy)
            if handle:
                self._resize_handle = handle
                self._drag_start = None
                self._move_start = None
                return
            # 2. 點在目前作用中印章的方框內 -> 整個移動
            if self._point_in_canvas_rect(cx, cy, active_stamp["custom_rect"]):
                self._move_start = (cx, cy, list(active_stamp["custom_rect"]))
                self._resize_handle = None
                self._drag_start = None
                return

        # 3. 點到「其他」印章的方框 -> 直接在預覽圖切換選取該印章（不影響清單的選取狀態），
        #    只取得移動/縮放權限，並立刻以這次按下開始移動它。
        hit_idx = self._hit_test_stamp_rect(cx, cy, exclude_index=active_idx)
        if hit_idx is not None:
            self._canvas_override_index = hit_idx
            new_active = self.stamps[hit_idx]
            self._move_start = (cx, cy, list(new_active["custom_rect"]))
            self._resize_handle = None
            self._drag_start = None
            self._draw_all_stamp_overlays()
            return

        # 4. 點在空白處
        if active_stamp is None:
            messagebox.showinfo("提示", "請先在左側「印章清單」新增或選取一個印章，再拖曳畫方框。")
            return
        if not self._active_has_full_permission():
            # 目前是透過預覽圖直接點選其他印章切換過來的，空白處拖曳不生效，
            # 避免手滑就把別人的方框整個重畫掉；要重畫請回清單選取這個印章。
            return
        self._resize_handle = None
        self._move_start = None
        self._drag_start = (cx, cy)

    def on_mouse_drag(self, event):
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)

        if self._resize_handle:
            stamp = self._active_stamp()
            if stamp is None or not stamp.get("custom_rect"):
                return
            s = self._view_scale
            pt_x, pt_y = cx / s, cy / s
            x0, y0, x1, y1 = stamp["custom_rect"]
            if self._resize_handle == "tl":
                x0, y0 = pt_x, pt_y
            elif self._resize_handle == "tr":
                x1, y0 = pt_x, pt_y
            elif self._resize_handle == "bl":
                x0, y1 = pt_x, pt_y
            elif self._resize_handle == "br":
                x1, y1 = pt_x, pt_y
            stamp["custom_rect"] = [x0, y0, x1, y1]
            self._draw_all_stamp_overlays()
            return

        if self._move_start is not None:
            stamp = self._active_stamp()
            if stamp is None:
                return
            start_cx, start_cy, orig_rect = self._move_start
            s = self._view_scale
            dx_pt = (cx - start_cx) / s
            dy_pt = (cy - start_cy) / s
            x0, y0, x1, y1 = orig_rect
            stamp["custom_rect"] = [x0 + dx_pt, y0 + dy_pt, x1 + dx_pt, y1 + dy_pt]
            self._draw_all_stamp_overlays()
            return

        if self._drag_start is None:
            return
        x0, y0 = self._drag_start
        if self._drag_rect_id:
            self.canvas.delete(self._drag_rect_id)
        self._drag_rect_id = self.canvas.create_rectangle(
            x0, y0, cx, cy, outline="#ffff55", width=2, dash=(4, 2))

    def on_mouse_up(self, event):
        if self._resize_handle:
            self._resize_handle = None
            stamp = self._active_stamp()
            if stamp is not None and stamp.get("custom_rect"):
                x0, y0, x1, y1 = stamp["custom_rect"]
                x0, x1 = sorted((x0, x1))
                y0, y1 = sorted((y0, y1))
                stamp["custom_rect"] = [x0, y0, x1, y1]
                self._refresh_stamp_listbox()
                self._draw_all_stamp_overlays()
            return

        if self._move_start is not None:
            self._move_start = None
            stamp = self._active_stamp()
            if stamp is not None and stamp.get("custom_rect"):
                self._refresh_stamp_listbox()
            return

        if self._drag_start is None or self._page_size_pt is None:
            return
        stamp = self._active_stamp()
        if self._drag_rect_id:
            self.canvas.delete(self._drag_rect_id)
            self._drag_rect_id = None
        if stamp is None:
            self._drag_start = None
            return
        x0, y0 = self._drag_start
        x1, y1 = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        x0, x1 = sorted((x0, x1))
        y0, y1 = sorted((y0, y1))
        s = self._view_scale
        stamp["custom_rect"] = [x0 / s, y0 / s, x1 / s, y1 / s]
        self._drag_start = None
        self._refresh_stamp_listbox()
        self._draw_all_stamp_overlays()

    def on_canvas_delete_key(self, event=None):
        """在預覽圖按 Delete：只清掉目前作用中印章「這個位置」（連同目前頁面尺寸存的範本），
        清單裡的這個印章（圖片、名稱、其他尺寸的範本）都不受影響。"""
        idx = self._active_stamp_index()
        if idx is None:
            return
        stamp = self.stamps[idx]
        if not stamp.get("custom_rect") and not stamp.get("rect_templates"):
            return
        stamp["custom_rect"] = None
        if self._page_size_pt is not None:
            key = self.page_size_key(*self._page_size_pt)
            (stamp.get("rect_templates") or {}).pop(key, None)
        self._refresh_stamp_listbox()
        self.refresh_template_list()
        self._draw_all_stamp_overlays()

    def on_mouse_motion(self, event):
        """滑鼠移動時（沒有按著拖曳）更新游標樣式，提示目前停在方框的哪個部位、
        點下去會做什麼動作：角點=縮放、框內=移動。"""
        if self._resize_handle or self._move_start is not None or self._drag_start is not None:
            return  # 拖曳過程中不要一直改游標
        if self._page_size_pt is None:
            return
        stamp = self._active_stamp()
        cursor = ""
        if stamp is not None and stamp.get("custom_rect"):
            cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
            handle = self._hit_test_handle(cx, cy)
            resize_cursors = {"tl": "size_nw_se", "br": "size_nw_se",
                               "tr": "size_ne_sw", "bl": "size_ne_sw"}
            if handle:
                cursor = resize_cursors.get(handle, "sizing")
            elif self._point_in_canvas_rect(cx, cy, stamp["custom_rect"]):
                cursor = "fleur"
        try:
            self.canvas.config(cursor=cursor)
        except tk.TclError:
            self.canvas.config(cursor="")

    # ---- config / run ----
    def collect_config(self):
        return {
            "file_list": list(self.file_list),
            "source_folder": self.source_folder_entry.get().strip(),
            "stamps": self.stamps,
            "stamp_all_pages": self.stamp_all_pages.get(),
            "flatten_annotations": self.flatten.get(),
            "backup_enabled": self.backup_enabled.get(),
        }

    def on_run(self):
        cfg = self.collect_config()
        target_files = resolve_effective_pdf_files(cfg)
        if not target_files:
            messagebox.showerror("錯誤", "請先在上方新增要蓋章的 PDF 檔案，或填寫來源資料夾")
            return
        stamps = cfg["stamps"]
        if not stamps:
            messagebox.showerror("錯誤", "請先在「印章清單」新增至少一個印章")
            return
        incomplete = []
        for s in stamps:
            label = s.get("name") or os.path.basename(s.get("image", "") or "") or "(未命名印章)"
            if not s.get("image") or not os.path.isfile(s.get("image", "")):
                incomplete.append(f"{label}：印章圖片無效")
            elif not s.get("custom_rect") and not s.get("rect_templates"):
                incomplete.append(f"{label}：尚未設定方框或範本")
        if incomplete:
            messagebox.showerror("錯誤", "以下印章設定不完整：\n" + "\n".join(incomplete))
            return
        if not messagebox.askyesno(
            "確認執行",
            f"即將對 {len(target_files)} 個檔案蓋上 {len(stamps)} 個印章，會直接覆蓋原始 PDF"
            f"（{'已開啟自動備份' if cfg['backup_enabled'] else '未開啟自動備份，無法復原'}），確定要繼續嗎？"
        ):
            return
        self.run_btn.state(["disabled"])
        run_in_thread(lambda: self.worker(cfg), on_done=lambda: self.after(0, lambda: self.run_btn.state(["!disabled"])))

    @staticmethod
    def compute_rect(rect_box, img_w, img_h):
        box_x0, box_y0, box_x1, box_y1 = rect_box
        box_w, box_h = box_x1 - box_x0, box_y1 - box_y0
        if box_w <= 0 or box_h <= 0:
            raise ValueError("印章方框必須有正確的寬度與高度")
        scale = min(box_w / img_w, box_h / img_h)
        w, h = img_w * scale, img_h * scale
        x0 = box_x0 + (box_w - w) / 2
        y0 = box_y0 + (box_h - h) / 2
        return fitz.Rect(x0, y0, x0 + w, y0 + h)

    def stamp_pdf(self, input_path, output_path, stamps, all_pages, flatten):
        """依序把 stamps 清單裡的每個印章都蓋到頁面上；每個印章各自的 rect_templates
        有給的話，會依「每一頁自己的尺寸」優先挑對應範本，沒有對應範本的頁面才退回
        使用該印章的 custom_rect（目前預覽中的方框）。"""
        fd, tmp_path = tempfile.mkstemp(prefix=".stamping_", suffix=".pdf", dir=os.path.dirname(output_path))
        os.close(fd)
        os.unlink(tmp_path)  # PyMuPDF 會自行建立輸出檔
        doc = None
        try:
            doc = fitz.open(input_path)

            prepared = []
            for _, stamp in self._layer_draw_order(list(enumerate(stamps))):
                image_path = stamp.get("image")
                if not image_path or not os.path.isfile(image_path):
                    continue
                with open(image_path, "rb") as f:
                    img_bytes = f.read()
                pix = fitz.Pixmap(img_bytes)
                prepared.append((
                    image_path, pix.width, pix.height,
                    stamp.get("custom_rect"), stamp.get("rect_templates") or {}
                ))

            for i, page in enumerate(doc):
                if not (all_pages or i == 0):
                    continue
                for image_path, img_w, img_h, custom_rect, rect_templates in prepared:
                    rect_box = custom_rect
                    if rect_templates:
                        key = self.page_size_key(page.rect.width, page.rect.height)
                        rect_box = rect_templates.get(key, custom_rect)
                    if not rect_box:
                        continue
                    rect = self.compute_rect(rect_box, img_w, img_h)
                    page.insert_image(rect, filename=image_path, keep_proportion=True, overlay=True)

            if flatten:
                doc.bake(annots=True, widgets=True)
            doc.save(tmp_path, garbage=4, deflate=True)
            doc.close()
            doc = None
            os.replace(tmp_path, output_path)
        finally:
            if doc is not None:
                doc.close()
            if os.path.exists(tmp_path):
                os.remove(tmp_path)

    def worker(self, cfg):
        log = self.log.log
        stamps = cfg["stamps"]
        all_pages = cfg["stamp_all_pages"]
        flatten = cfg["flatten_annotations"]
        backup_enabled = cfg.get("backup_enabled", True)

        # Pipeline 會明確傳入本次產出的檔案，避免把上一次殘留的 PDF 再次蓋章；
        # 單獨使用本分頁時，則用檔案清單/來源資料夾解析出這次要處理的檔案。
        pdf_files = cfg.get("pdf_files")
        if pdf_files is None:
            pdf_files = resolve_effective_pdf_files(cfg)
        else:
            pdf_files = [f for f in pdf_files if os.path.isfile(f)]
        if not pdf_files:
            log("找不到任何 PDF 檔案。")
            return

        timestamp = time.strftime("%Y%m%d_%H%M%S") if backup_enabled else None
        log(f"共 {len(pdf_files)} 個 PDF、{len(stamps)} 個印章，開始蓋章"
            + ("（會先備份原檔再覆蓋）..." if backup_enabled else "（會直接覆蓋原檔，未啟用自動備份）..."))
        success, fail_list = 0, []
        for pdf_path in pdf_files:
            filename = os.path.basename(pdf_path)
            log(f"處理中: {filename}")
            try:
                if timestamp:
                    backup_dir = os.path.join(os.path.dirname(pdf_path), "_backup", timestamp)
                    os.makedirs(backup_dir, exist_ok=True)
                    shutil.copy2(pdf_path, os.path.join(backup_dir, filename))
                self.stamp_pdf(pdf_path, pdf_path, stamps, all_pages, flatten)
                success += 1
            except Exception as e:
                log(f"  失敗: {e}")
                fail_list.append(filename)
        log(f"\n完成！成功處理 {success} / {len(pdf_files)} 個檔案。")
        if fail_list:
            log("以下檔案處理失敗：")
            for name in fail_list:
                log(f"  - {name}")
        if timestamp:
            log("原始檔案已各自備份到所在資料夾的 _backup/ 子資料夾（如蓋錯位置可從那裡復原）。")




# =================================================================
# TAB 0 - PIPELINE（總覽 / 自動化）
# =================================================================
class PipelineTab(ttk.Frame):
    """讓使用者勾選要跑哪幾步，然後一次執行完。
    「Pipeline 工作資料夾」模式：固定用 01_拆分/02_複製工作表/03_PDF/04_蓋章結果
    這 4 個位置編號子資料夾，各步驟依「位置」對應輸入輸出，不管該步驟這次有沒有勾選執行，
    子資料夾位置都固定，方便你只重跑某幾步（例如檔案已經放在 02_複製工作表，只想跑後面幾步）。"""

    KEY = "pipeline"

    SUBFOLDERS = {
        "split": "01_拆分",
        "sheet_copy": "02_複製工作表",
        "pdf": "03_PDF",
        "stamp": "04_蓋章結果",
    }

    def __init__(self, master, cfg, split_tab, sheet_copy_tab, pdf_tab, stamp_tab):
        super().__init__(master, padding=12)
        self.cfg = cfg.get(self.KEY, {})
        self.split_tab = split_tab
        self.sheet_copy_tab = sheet_copy_tab
        self.pdf_tab = pdf_tab
        self.stamp_tab = stamp_tab

        ttk.Label(
            self, text="依序執行：1.拆分工作表 -> 2.複製工作表 -> 3.Excel轉PDF -> 4.PDF蓋章",
            justify="left"
        ).pack(anchor="w", pady=(0, 8))

        step_frame = ttk.LabelFrame(self, text="要執行的步驟")
        step_frame.pack(fill="x", pady=(0, 8))

        self.run_split = tk.BooleanVar(value=self.cfg.get("run_split", True))
        self.run_sheet_copy = tk.BooleanVar(value=self.cfg.get("run_sheet_copy", True))
        self.run_pdf = tk.BooleanVar(value=self.cfg.get("run_pdf", True))
        self.run_stamp = tk.BooleanVar(value=self.cfg.get("run_stamp", True))

        ttk.Checkbutton(step_frame, text="1. 拆分工作表", variable=self.run_split).pack(anchor="w", padx=6, pady=2)
        ttk.Checkbutton(step_frame, text="2. 複製工作表", variable=self.run_sheet_copy).pack(anchor="w", padx=6, pady=2)
        ttk.Checkbutton(step_frame, text="3. Excel 轉 PDF", variable=self.run_pdf).pack(anchor="w", padx=6, pady=2)
        ttk.Checkbutton(step_frame, text="4. PDF 蓋印章", variable=self.run_stamp).pack(anchor="w", padx=6, pady=2)

        mode_frame = ttk.LabelFrame(self, text="輸出方式")
        mode_frame.pack(fill="x", pady=(0, 8))

        self.mode_var = tk.StringVar(value=self.cfg.get("mode", "workspace"))
        ttk.Radiobutton(
            mode_frame, text="使用 Pipeline 工作資料夾（自動建立子資料夾、自動串接，不用理會各分頁自己的路徑設定）",
            variable=self.mode_var, value="workspace", command=self._refresh_mode
        ).pack(anchor="w", padx=6, pady=(4, 0))

        ws_row = ttk.Frame(mode_frame)
        ws_row.pack(anchor="w", padx=24, pady=(0, 4), fill="x")
        ttk.Label(ws_row, text="工作資料夾：").pack(side="left")
        self.workspace_entry = ttk.Entry(ws_row, width=44)
        self.workspace_entry.insert(0, self.cfg.get("workspace_folder", ""))
        self.workspace_entry.pack(side="left", padx=4)
        self.workspace_browse_btn = ttk.Button(
            ws_row, text="瀏覽...", command=lambda: pick_folder(self.workspace_entry))
        self.workspace_browse_btn.pack(side="left")

        ttk.Label(
            mode_frame,
            text="執行時會自動建立：工作資料夾/01_拆分、02_複製工作表、03_PDF、04_蓋章結果\n"
                 "各步驟固定對應到自己編號的子資料夾，不管這次有沒有勾選執行，位置都不會變，\n"
                 "方便你只想重跑某幾步時，直接把檔案放進對應編號的子資料夾。",
            foreground="#888", justify="left"
        ).pack(anchor="w", padx=24, pady=(0, 6))

        ttk.Radiobutton(
            mode_frame, text="完全依照各分頁自己的設定（進階／手動串接，適合你想自訂每一步輸出到不同位置）",
            variable=self.mode_var, value="manual", command=self._refresh_mode
        ).pack(anchor="w", padx=6, pady=(0, 6))

        self._refresh_mode()

        btn_row = ttk.Frame(self)
        btn_row.pack(anchor="w", pady=4)
        self.run_btn = ttk.Button(btn_row, text="開始執行全部", command=self.on_run)
        self.run_btn.pack(side="left")
        ttk.Label(
            btn_row, text="  （各步驟的詳細紀錄請切換到該分頁查看）", foreground="#888"
        ).pack(side="left")

        self.log = LogBox(self)
        self.log.pack(fill="both", expand=True, pady=(8, 0))

    def _refresh_mode(self):
        state = "normal" if self.mode_var.get() == "workspace" else "disabled"
        self.workspace_entry.config(state=state)
        self.workspace_browse_btn.config(state=state)

    def collect_config(self):
        return {
            "run_split": self.run_split.get(),
            "run_sheet_copy": self.run_sheet_copy.get(),
            "run_pdf": self.run_pdf.get(),
            "run_stamp": self.run_stamp.get(),
            "mode": self.mode_var.get(),
            "workspace_folder": self.workspace_entry.get().strip(),
        }

    def _subfolder(self, workspace, key):
        return os.path.join(workspace, self.SUBFOLDERS[key])

    def on_run(self):
        if not (self.run_split.get() or self.run_sheet_copy.get()
                or self.run_pdf.get() or self.run_stamp.get()):
            messagebox.showwarning("提示", "請至少勾選一個要執行的步驟。")
            return

        mode = self.mode_var.get()
        workspace = self.workspace_entry.get().strip()
        if mode == "workspace" and not workspace:
            messagebox.showerror("錯誤", "請選擇「Pipeline 工作資料夾」，或改選「完全依照各分頁自己的設定」。")
            return

        steps = []

        split_cfg = self.split_tab.collect_config()
        copy_cfg = self.sheet_copy_tab.collect_config()
        pdf_cfg = self.pdf_tab.collect_config()
        stamp_cfg = self.stamp_tab.collect_config()

        if mode == "workspace":
            os.makedirs(workspace, exist_ok=True)
            for key in self.SUBFOLDERS:
                os.makedirs(self._subfolder(workspace, key), exist_ok=True)

            split_cfg["output_folder"] = self._subfolder(workspace, "split")

            copy_cfg["source_folder"] = self._subfolder(workspace, "split")
            copy_cfg["output_mode"] = "new"
            copy_cfg["output_folder"] = self._subfolder(workspace, "sheet_copy")

            pdf_cfg["source_folder"] = self._subfolder(workspace, "sheet_copy")
            pdf_cfg["output_folder"] = self._subfolder(workspace, "pdf")

            # 蓋章是直接在資料夾內覆蓋，所以先把 03_PDF 的 PDF 複製一份到 04_蓋章結果，
            # 再對 04_蓋章結果 蓋章，這樣 03_PDF 的原始檔案不會被動到。
            stamp_cfg["source_folder"] = self._subfolder(workspace, "stamp")

        if self.run_split.get():
            if not os.path.isfile(split_cfg["source_file"]):
                messagebox.showerror("錯誤", "步驟1：請選擇有效的來源活頁簿檔案")
                return
            steps.append(("拆分工作表", self.split_tab.worker, split_cfg))
        if self.run_sheet_copy.get():
            if not os.path.isfile(copy_cfg["sample_file"]):
                messagebox.showerror("錯誤", "步驟2：請選擇有效的範例檔案")
                return
            steps.append(("複製工作表", self.sheet_copy_tab.worker, copy_cfg))
        if self.run_pdf.get():
            # 如果這次也一起跑「複製工作表」，Tab3 的來源資料夾現在還是空的很正常
            # （複製工作表還沒真的執行），不用預先檢查有沒有檔案，跑到那一步自然就有了。
            # 只有「這次不跑複製工作表」時，才需要現在就確認資料夾已經有東西可轉。
            skip_precheck = mode == "workspace" and self.run_sheet_copy.get()
            if not skip_precheck and not resolve_effective_source_files(pdf_cfg):
                messagebox.showerror("錯誤", "步驟3：請選擇有效的來源資料夾，或在該分頁新增要轉換的檔案")
                return
            steps.append(("Excel 轉 PDF", self.pdf_tab.worker, pdf_cfg))
        if self.run_stamp.get():
            stamps = stamp_cfg.get("stamps") or []
            if not stamps:
                messagebox.showerror("錯誤", "步驟4：請先在印章清單新增至少一個印章")
                return
            incomplete = [
                s for s in stamps
                if not s.get("image") or not os.path.isfile(s.get("image", ""))
                or (not s.get("custom_rect") and not s.get("rect_templates"))
            ]
            if incomplete:
                messagebox.showerror("錯誤", "步驟4：印章清單裡有印章尚未設定圖片或方框位置，請先到該分頁確認")
                return
            steps.append(("PDF 蓋章", self.stamp_tab.worker, stamp_cfg))

        self.run_btn.state(["disabled"])
        run_in_thread(
            lambda: self.worker(steps, mode, workspace),
            on_done=lambda: self.after(0, lambda: self.run_btn.state(["!disabled"]))
        )

    def worker(self, steps, mode, workspace):
        log = self.log.log
        log(f"=== 開始執行 Pipeline，共 {len(steps)} 個步驟（模式：{'工作資料夾' if mode == 'workspace' else '手動'}）===")

        for i, (name, fn, cfg) in enumerate(steps, start=1):
            if mode == "workspace" and name == "PDF 蓋章":
                pdf_folder = self._subfolder(workspace, "pdf")
                stamp_folder = self._subfolder(workspace, "stamp")
                copied_paths = []
                for f in glob.glob(os.path.join(pdf_folder, "*.pdf")):
                    destination = os.path.join(stamp_folder, os.path.basename(f))
                    shutil.copy2(f, destination)
                    copied_paths.append(destination)
                cfg["pdf_files"] = copied_paths
                log(f"（工作資料夾模式）已複製本次 {len(copied_paths)} 個 PDF 從 03_PDF 到 04_蓋章結果，準備蓋章")

            log(f"\n--- 步驟 {i}/{len(steps)}：{name} 開始（詳細紀錄請切換到該分頁）---")
            try:
                fn(cfg)
                log(f"--- 步驟 {i}/{len(steps)}：{name} 已結束 ---")
            except Exception as e:
                log(f"--- 步驟 {i}/{len(steps)}：{name} 發生未預期錯誤：{e} ---")
        log("\n=== Pipeline 全部步驟已跑完，請切換各分頁確認結果 ===")


# =================================================================
# MAIN APP
# =================================================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel 工作流整合工具（拆分 / 複製工作表 / 轉PDF / 蓋章）")
        self.geometry("1080x820")
        configure_ttk_styles()

        self.cfg = load_config()
        self.profiles = load_profiles()

        self._build_profile_bar()

        self.status_var = tk.StringVar(value="就緒")
        _STATUS_VAR_HOLDER["var"] = self.status_var
        status_bar = ttk.Label(self, textvariable=self.status_var, anchor="w",
                                relief="sunken", padding=(8, 3))
        status_bar.pack(side="bottom", fill="x")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True)
        self.notebook = nb

        self.split_tab = ScrollableTabHost(nb, SplitTab, self.cfg)
        self.sheet_copy_tab = ScrollableTabHost(nb, SheetCopyTab, self.cfg)
        self.pdf_tab = ScrollableTabHost(nb, PdfTab, self.cfg)
        self.stamp_tab = ScrollableTabHost(nb, StampTab, self.cfg)
        self.pipeline_tab = ScrollableTabHost(
            nb, PipelineTab, self.cfg,
            self.split_tab, self.sheet_copy_tab, self.pdf_tab, self.stamp_tab)

        nb.add(self.pipeline_tab, text="🚀 總覽 / 自動化")
        nb.add(self.split_tab, text="1. 拆分工作表")
        nb.add(self.sheet_copy_tab, text="2. 複製工作表")
        nb.add(self.pdf_tab, text="3. Excel 轉 PDF")
        nb.add(self.stamp_tab, text="4. PDF 蓋印章")

        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(50, self._poll_ui_tasks)

    def _poll_ui_tasks(self):
        while True:
            try:
                fn, args, kwargs = UI_TASKS.get_nowait()
            except queue.Empty:
                break
            try:
                fn(*args, **kwargs)
            except tk.TclError:
                # 視窗關閉後，捨棄尚未處理完的背景工作 UI 通知。
                pass
        if self.winfo_exists():
            self.after(50, self._poll_ui_tasks)

    # ---- 具名設定檔 (Profiles) ----
    def _build_profile_bar(self):
        bar = ttk.Frame(self, padding=(10, 8, 10, 4))
        bar.pack(fill="x")
        ttk.Label(bar, text="設定範本(Profile)：").pack(side="left")
        self.profile_var = tk.StringVar()
        self.profile_combo = ttk.Combobox(
            bar, textvariable=self.profile_var, state="readonly", width=30,
            values=list(self.profiles.keys()))
        self.profile_combo.pack(side="left", padx=4)
        self.profile_combo.bind("<<ComboboxSelected>>", lambda e: self.load_profile())

        ttk.Button(bar, text="載入", command=self.load_profile).pack(side="left", padx=2)
        ttk.Button(bar, text="另存新範本...", command=self.save_profile_as).pack(side="left", padx=2)
        ttk.Button(bar, text="更新目前範本", command=self.update_current_profile).pack(side="left", padx=2)
        ttk.Button(bar, text="刪除範本", command=self.delete_profile).pack(side="left", padx=2)
        ttk.Label(
            bar, text="（範本會記住 4 個分頁 + 總覽分頁的所有參數，適合每個專案/客戶各存一份）",
            foreground="#888"
        ).pack(side="left", padx=8)

    def collect_all_config(self):
        return {
            SplitTab.KEY: self.split_tab.collect_config(),
            SheetCopyTab.KEY: self.sheet_copy_tab.collect_config(),
            PdfTab.KEY: self.pdf_tab.collect_config(),
            StampTab.KEY: self.stamp_tab.collect_config(),
            PipelineTab.KEY: self.pipeline_tab.collect_config(),
        }

    def apply_config_to_tabs(self, cfg):
        """用一份設定檔 dict 重建所有分頁（做法：整個 App 重新建立分頁最單純可靠）。"""
        self.sheet_copy_tab.close_preview_excel()

        for child in self.notebook.tabs():
            self.notebook.forget(child)
        self.split_tab.destroy()
        self.sheet_copy_tab.destroy()
        self.pdf_tab.destroy()
        self.stamp_tab.destroy()
        self.pipeline_tab.destroy()

        self.split_tab = ScrollableTabHost(self.notebook, SplitTab, cfg)
        self.sheet_copy_tab = ScrollableTabHost(self.notebook, SheetCopyTab, cfg)
        self.pdf_tab = ScrollableTabHost(self.notebook, PdfTab, cfg)
        self.stamp_tab = ScrollableTabHost(self.notebook, StampTab, cfg)
        self.pipeline_tab = ScrollableTabHost(
            self.notebook, PipelineTab, cfg, self.split_tab, self.sheet_copy_tab,
            self.pdf_tab, self.stamp_tab)

        self.notebook.add(self.pipeline_tab, text="🚀 總覽 / 自動化")
        self.notebook.add(self.split_tab, text="1. 拆分工作表")
        self.notebook.add(self.sheet_copy_tab, text="2. 複製工作表")
        self.notebook.add(self.pdf_tab, text="3. Excel 轉 PDF")
        self.notebook.add(self.stamp_tab, text="4. PDF 蓋印章")

    def load_profile(self):
        name = self.profile_var.get()
        if not name or name not in self.profiles:
            return
        self.apply_config_to_tabs(self.profiles[name])

    def save_profile_as(self):
        name = self._ask_profile_name()
        if not name:
            return
        self.profiles[name] = self.collect_all_config()
        save_profiles(self.profiles)
        self.profile_combo["values"] = list(self.profiles.keys())
        self.profile_var.set(name)
        messagebox.showinfo("已儲存", f"已另存為範本「{name}」")

    def update_current_profile(self):
        name = self.profile_var.get()
        if not name:
            messagebox.showwarning("提示", "請先在下拉選單選擇一個要更新的範本，或用「另存新範本」建立。")
            return
        self.profiles[name] = self.collect_all_config()
        save_profiles(self.profiles)
        messagebox.showinfo("已更新", f"已用目前設定更新範本「{name}」")

    def delete_profile(self):
        name = self.profile_var.get()
        if not name or name not in self.profiles:
            return
        if not messagebox.askyesno("確認刪除", f"確定要刪除範本「{name}」嗎？"):
            return
        del self.profiles[name]
        save_profiles(self.profiles)
        self.profile_combo["values"] = list(self.profiles.keys())
        self.profile_var.set("")

    def _ask_profile_name(self):
        dlg = tk.Toplevel(self)
        dlg.title("另存新範本")
        dlg.geometry("340x120")
        ttk.Label(dlg, text="範本名稱（例如：A公司-消防監測表）：").pack(padx=10, pady=(14, 4), anchor="w")
        var = tk.StringVar()
        entry = ttk.Entry(dlg, textvariable=var, width=36)
        entry.pack(padx=10)
        entry.focus_set()
        result = {"name": None}

        def confirm():
            result["name"] = var.get().strip()
            dlg.destroy()

        ttk.Button(dlg, text="確定", command=confirm).pack(pady=10)
        dlg.bind("<Return>", lambda e: confirm())
        dlg.grab_set()
        self.wait_window(dlg)
        return result["name"]

    def on_close(self):
        self.sheet_copy_tab.close_preview_excel()
        save_config(self.collect_all_config())
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
