# -*- coding: utf-8 -*-
"""
NEIS 평어 자동 붙여넣기 (Windows 전용)

사용 순서
  1) [양식 내보내기]로 엑셀 양식을 만든 뒤 번호·평어를 채워 저장
  2) [파일 불러오기] → 표에서 내용 확인 → [내용 확인 완료]
  3) 시작·끝 번호 선택
  4) NEIS에서 '시작 번호' 학생의 입력칸을 클릭해 두고 [시작] → 5초 뒤 시작
     (5초 안에 NEIS 입력칸을 한 번 더 클릭해도 됩니다)

멈추기: ESC 키, 또는 마우스를 화면 모서리로 이동
"""
import csv
import ctypes
import ctypes.wintypes as wt
import datetime
import os
import queue
import re
import sys
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ---------------------------------------------------------------- DPI 설정
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# ---------------------------------------------------------------- 외부 패키지
_missing = []
try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:
    _missing.append("openpyxl")
try:
    import pyperclip
except ImportError:
    _missing.append("pyperclip")
try:
    import uiautomation as auto
except ImportError:
    _missing.append("uiautomation")

APP_TITLE = "NEIS 평어 자동 붙여넣기"
BATCH_SIZE = 5          # 몇 명마다 '계속할까요?'를 물을지
START_DELAY = 5         # 시작 전 대기(초)
AFTER_TAB_WAIT = 1.0    # TAB 후 대기(초)
NEIS_BYTE_LIMIT = 1500  # 참고용: NEIS는 한글 1자를 3바이트로 셈

# ---------------------------------------------------------------- Win32
user32 = ctypes.windll.user32
user32.GetForegroundWindow.restype = wt.HWND
user32.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
user32.GetWindowTextLengthW.argtypes = [wt.HWND]
user32.GetWindowTextW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
user32.SetForegroundWindow.argtypes = [wt.HWND]
user32.IsIconic.argtypes = [wt.HWND]
user32.IsWindow.argtypes = [wt.HWND]
user32.ShowWindow.argtypes = [wt.HWND, ctypes.c_int]
user32.MonitorFromPoint.argtypes = [wt.POINT, wt.DWORD]
user32.MonitorFromPoint.restype = wt.HMONITOR
user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
user32.GetAsyncKeyState.restype = ctypes.c_short


class MONITORINFO(ctypes.Structure):
    _fields_ = [("cbSize", wt.DWORD), ("rcMonitor", wt.RECT),
                ("rcWork", wt.RECT), ("dwFlags", wt.DWORD)]


user32.GetMonitorInfoW.argtypes = [wt.HMONITOR, ctypes.POINTER(MONITORINFO)]

VK_TAB, VK_CONTROL, VK_ESCAPE, VK_A, VK_V = 0x09, 0x11, 0x1B, 0x41, 0x56
KEYEVENTF_KEYUP = 0x0002
MY_PID = os.getpid()


def key_down(vk):
    user32.keybd_event(vk, 0, 0, 0)


def key_up(vk):
    user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)


def press(vk):
    key_down(vk)
    time.sleep(0.03)
    key_up(vk)


def ctrl(vk):
    key_down(VK_CONTROL)
    time.sleep(0.04)
    press(vk)
    time.sleep(0.04)
    key_up(VK_CONTROL)


def foreground():
    return user32.GetForegroundWindow()


def window_pid(hwnd):
    pid = wt.DWORD()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    return pid.value


def window_title(hwnd):
    if not hwnd:
        return ""
    n = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(n + 1)
    user32.GetWindowTextW(hwnd, buf, n + 1)
    return buf.value


def bring_to_front(hwnd, timeout=1.5):
    """창을 앞으로 가져온다. 브라우저는 마지막으로 클릭한 입력칸에 포커스를 되돌려 준다."""
    if not hwnd or not user32.IsWindow(hwnd):
        return False
    if foreground() == hwnd:
        return True
    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, 9)  # SW_RESTORE
    user32.SetForegroundWindow(hwnd)
    end = time.time() + timeout
    while time.time() < end:
        if foreground() == hwnd:
            return True
        time.sleep(0.05)
    return False


def mouse_in_corner(margin=4):
    pt = wt.POINT()
    user32.GetCursorPos(ctypes.byref(pt))
    hmon = user32.MonitorFromPoint(pt, 2)  # MONITOR_DEFAULTTONEAREST
    mi = MONITORINFO()
    mi.cbSize = ctypes.sizeof(MONITORINFO)
    if not user32.GetMonitorInfoW(hmon, ctypes.byref(mi)):
        return False
    r = mi.rcMonitor
    at_x = pt.x <= r.left + margin or pt.x >= r.right - 1 - margin
    at_y = pt.y <= r.top + margin or pt.y >= r.bottom - 1 - margin
    return at_x and at_y


def esc_pressed():
    return bool(user32.GetAsyncKeyState(VK_ESCAPE) & 0x8000)


# ---------------------------------------------------------------- 텍스트 도우미
def neis_bytes(text):
    """NEIS 방식 바이트 수(한글 등 3바이트, 영문·숫자·공백 1바이트, 줄바꿈 2바이트)."""
    total = 0
    for ch in text:
        if ch == "\n":
            total += 2
        elif ord(ch) < 128:
            total += 1
        else:
            total += 3
    return total


def norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip()


# ---------------------------------------------------------------- 파일 읽기/쓰기
DEFAULT_SUBJECTS = ["국어", "사회", "도덕", "수학", "과학", "실과", "체육",
                    "음악", "미술", "영어", "창체", "여분1", "여분2"]
GUIDE_SHEET = "안내"


def export_template(path, subjects=DEFAULT_SUBJECTS, count=30):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name in subjects:
        ws = wb.create_sheet(name)
        ws.append(["번호", "평어"])
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DDEBF7")
            c.alignment = Alignment(horizontal="center")
        for i in range(1, count + 1):
            ws.append([i, ""])
            ws.cell(row=i + 1, column=2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 100
        ws.freeze_panes = "A2"

    info = wb.create_sheet(GUIDE_SHEET)
    lines = [
        "이 파일 작성 방법",
        "1. 과목마다 시트가 하나씩 있습니다. 시트 A열(번호)에 학생 번호, B열(평어)에 평어를 적습니다.",
        "2. 시트 이름은 마음대로 바꿔도 됩니다(예: '여분1' → '자율활동'). 프로그램에 바꾼 이름 그대로 나옵니다.",
        "3. 쓰지 않는 과목 시트는 비워 두거나 지우세요. 평어가 하나도 없는 시트는 불러오지 않습니다.",
        "4. 시트를 복사해서 과목을 더 늘려도 됩니다. 이 '안내' 시트는 불러오지 않습니다.",
        "5. 각 시트의 첫 줄(번호, 평어)은 지우지 마세요.",
        "6. 번호는 NEIS 화면의 학생 순서와 같아야 합니다. 전출 등으로 NEIS에 없는 번호는 행을 지우세요.",
        "7. 학생 수가 30명보다 많으면 아래로 이어서 적고, 적으면 남는 행은 비워 두거나 지우세요.",
        "8. CSV 파일(번호,평어 두 열)도 불러올 수 있습니다. 이때 과목 이름은 파일 이름이 됩니다.",
    ]
    for ln in lines:
        info.append([ln])
    info["A1"].font = Font(bold=True)
    info.column_dimensions["A"].width = 110
    wb.save(path)


def _rows_from_csv(path):
    for enc in ("utf-8-sig", "cp949", "utf-16"):
        try:
            with open(path, newline="", encoding=enc) as f:
                return [row for row in csv.reader(f)]
        except (UnicodeDecodeError, UnicodeError):
            continue
    raise ValueError("CSV 파일의 글자 인코딩을 알 수 없습니다. UTF-8로 다시 저장해 주세요.")


class EmptySheet(Exception):
    pass


def parse_rows(rows):
    """시트(또는 CSV)의 행들 → (records[(번호, 평어)], warnings[str]).
    평어가 하나도 없으면 EmptySheet, 고쳐야 하는 문제는 ValueError."""
    rows = [list(r) for r in rows if r and any(v not in (None, "") for v in r)]
    if not rows:
        raise EmptySheet()

    # 머리글에서 '번호', '평어' 열 찾기 (없으면 1·2열)
    num_col, txt_col, start = 0, 1, 0
    header = [str(v).strip() if v is not None else "" for v in rows[0]]
    if "번호" in header or "평어" in header:
        if "번호" in header:
            num_col = header.index("번호")
        if "평어" in header:
            txt_col = header.index("평어")
        start = 1
    else:
        try:
            int(float(str(rows[0][0]).strip()))
        except (ValueError, TypeError, IndexError):
            start = 1  # 다른 이름의 머리글

    records, warnings, seen = [], [], {}
    for i, r in enumerate(rows[start:], start=start + 1):
        raw_num = r[num_col] if len(r) > num_col else None
        text = r[txt_col] if len(r) > txt_col else None
        text = "" if text is None else str(text).replace("\r\n", "\n").replace("\r", "\n").strip()
        if raw_num in (None, ""):
            if text:
                warnings.append(f"번호가 빈 행이 있어 제외했습니다.")
            continue
        try:
            num = int(float(str(raw_num).strip()))
        except ValueError:
            warnings.append(f"번호 '{raw_num}'을(를) 숫자로 읽을 수 없어 그 행을 제외했습니다.")
            continue
        if not text:
            continue  # 평어 없는 행은 조용히 제외 (양식의 빈 행)
        if num in seen:
            raise ValueError(f"번호 {num}이(가) 두 번 나옵니다.")
        seen[num] = i
        records.append((num, text))

    if not records:
        raise EmptySheet()
    records.sort(key=lambda x: x[0])
    for num, text in records:
        if "\n" in text:
            warnings.append(f"{num}번: 평어 안에 줄바꿈이 있습니다.")
        if neis_bytes(text) > NEIS_BYTE_LIMIT:
            warnings.append(f"{num}번: {neis_bytes(text)}바이트로 {NEIS_BYTE_LIMIT}바이트를 넘습니다.")
    return records, warnings


def load_file(path):
    """반환: (subjects, problems)
       subjects: {과목(시트) 이름: (records, warnings)}  — 시트 순서대로
       problems: [(시트 이름, 이유)]  — 불러오지 못한 시트 (빈 시트는 '비어 있음')
    파일 자체를 읽을 수 없으면 ValueError."""
    ext = os.path.splitext(path)[1].lower()
    sheets = []
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                if ws.title.strip() == GUIDE_SHEET:
                    continue
                sheets.append((ws.title.strip(), list(ws.iter_rows(values_only=True))))
        finally:
            wb.close()
    elif ext in (".csv", ".txt"):
        sheets.append((os.path.splitext(os.path.basename(path))[0], _rows_from_csv(path)))
    elif ext == ".xls":
        raise ValueError(".xls(옛 엑셀) 형식은 읽을 수 없습니다. 엑셀에서 .xlsx로 다시 저장해 주세요.")
    else:
        raise ValueError("엑셀(.xlsx) 또는 CSV(.csv) 파일만 불러올 수 있습니다.")

    subjects, problems = {}, []
    for name, rows in sheets:
        try:
            subjects[name] = parse_rows(rows)
        except EmptySheet:
            problems.append((name, "비어 있음"))
        except ValueError as e:
            problems.append((name, str(e)))
    return subjects, problems


# ---------------------------------------------------------------- 입력칸 검사 (UI Automation)
class FieldInfo:
    def __init__(self, ctrl):
        self.ctrl = ctrl
        self.type = ctrl.ControlTypeName
        self.cls = ctrl.ClassName
        self.name = ctrl.Name
        r = ctrl.BoundingRectangle
        self.left, self.top, self.width, self.height = r.left, r.top, r.width(), r.height()
        vp = ctrl.GetPattern(auto.PatternId.ValuePattern)
        self.editable = vp is not None and not vp.IsReadOnly
        self.value = vp.Value if vp is not None else None
        # NEIS 칸 이름 예: '7행 마지막 열 학기말 종합의견', '23행 마지막 열 마지막 행 학기말 종합의견'
        m = re.search(r"(\d+)\s*행", self.name or "")
        self.row = int(m.group(1)) if m else None
        self.is_last_row = "마지막 행" in (self.name or "")

    def dump(self):
        try:
            rid = self.ctrl.GetRuntimeId()
        except Exception:
            rid = "?"
        v = self.value if self.value is not None else None
        return (f"종류={self.type} 클래스={self.cls!r} 이름={(self.name or '')[:30]!r} "
                f"위치=(x{self.left}, y{self.top}, 폭{self.width}, 높이{self.height}) "
                f"쓰기가능={self.editable} 줄={self.row}{'(마지막)' if self.is_last_row else ''} ID={rid} 내용={(v[:40] if v else v)!r}")

    def describe(self):
        nm = (self.name or "")[:20]
        return f"{self.type}{' ' + repr(nm) if nm else ''}"


def get_focused_field(tries=6):
    last = None
    for _ in range(tries):
        try:
            c = auto.GetFocusedControl()
            if c is not None:
                last = FieldInfo(c)
                if last.editable:
                    return last
        except Exception:
            pass
        time.sleep(0.25)
    return last


def read_value(field):
    try:
        vp = field.ctrl.GetPattern(auto.PatternId.ValuePattern)
        return vp.Value if vp is not None else None
    except Exception:
        return None


class Abort(Exception):
    pass


# ---------------------------------------------------------------- 화면 색·글꼴 (Figma 시안 기준)
FONT = "맑은 고딕"
COL = dict(
    bg="#F3F5F9", card="#FFFFFF", border="#E1E6EE", navy="#1F3A5F", navy_sub="#B9C7DA",
    navy_chip="#35506F", text="#1B2430", muted="#6B7685", faint="#8A94A3", sub="#4B5563",
    primary="#2563EB", primary_hover="#1D4ED8", primary_soft="#EAF1FE", head="#F6F8FB",
    green="#16A34A", disabled="#C3CBD6",
)
TONES = {  # 배지: (배경, 글자)
    "green": ("#E3F4E8", "#157F3B"), "amber": ("#FFF3D6", "#8A5A00"), "red": ("#FDE7E7", "#B42318"),
    "gray": ("#EEF2F7", "#4B5563"), "blue": ("#E6EEFD", "#1D4ED8"),
}
ROW_BG = {"done": "#F3FBF5", "fail": "#FDECEC", "warn": "#FFF9E8", "next": "#EEF4FF"}
STATUS_TEXT = {"done": "완료", "fail": "멈춤", "warn": "주의", "next": "다음", "": "대기"}


def card(parent, **kw):
    return tk.Frame(parent, bg=COL["card"], highlightthickness=1, highlightbackground=COL["border"], **kw)


def badge(parent, text, tone="gray", bg_parent=None):
    b, f = TONES[tone]
    return tk.Label(parent, text=text, bg=b, fg=f, font=(FONT, 9, "bold"), padx=8, pady=1)


class FlatButton(tk.Label):
    """색을 마음대로 쓸 수 있는 평평한 버튼."""
    KINDS = {
        "primary": dict(bg=COL["primary"], fg="#FFFFFF", hover=COL["primary_hover"], border=None),
        "secondary": dict(bg="#FFFFFF", fg=COL["text"], hover="#F1F4F8", border="#CBD3DE"),
        "light": dict(bg="#FFFFFF", fg=COL["navy"], hover="#E8EEF6", border=None),
        "ondark": dict(bg=COL["navy"], fg="#FFFFFF", hover="#2B4A73", border="#8FA6C4"),
        "danger": dict(bg="#FFFFFF", fg="#B42318", hover="#FDF0EF", border="#F3B8B3"),
        "success": dict(bg=TONES["green"][0], fg=TONES["green"][1], hover=TONES["green"][0], border=None),
    }

    def __init__(self, parent, text, command, kind="primary", big=False):
        self.k = self.KINDS[kind]
        super().__init__(parent, text=text, cursor="hand2",
                         font=(FONT, 12 if big else 10, "bold"),
                         padx=26 if big else 14, pady=9 if big else 5,
                         highlightthickness=1 if self.k["border"] else 0,
                         highlightbackground=self.k["border"] or self.k["bg"])
        self.command = command
        self.enabled = True
        self.static = False  # True: 색은 그대로, 눌러도 반응 없음 (완료 표시용)
        self._paint(self.k["bg"])
        self.bind("<Enter>", lambda e: self.enabled and not self.static and self._paint(self.k["hover"]))
        self.bind("<Leave>", lambda e: self._paint(self.k["bg"]))
        self.bind("<Button-1>", lambda e: self.enabled and not self.static and self.command())

    def set_static(self, on):
        self.static = on
        self.config(cursor="arrow" if on else "hand2")
        self._paint(self.k["bg"])

    def _paint(self, bg):
        if self.enabled:
            self.config(bg=bg, fg=self.k["fg"], highlightbackground=self.k["border"] or self.k["bg"])
        else:
            self.config(bg="#EEF1F5", fg=COL["disabled"], cursor="arrow", highlightbackground="#E1E6EE")

    def set_enabled(self, on):
        self.enabled = on
        self.config(cursor="hand2" if on else "arrow")
        self._paint(self.k["bg"])

    def set_kind(self, kind):
        self.k = self.KINDS[kind]
        self.config(highlightthickness=1 if self.k["border"] else 0,
                    highlightbackground=self.k["border"] or self.k["bg"])
        self._paint(self.k["bg"])


# ---------------------------------------------------------------- 메인 앱
class App:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.geometry("1040x820")
        root.minsize(900, 700)
        root.configure(bg=COL["bg"])
        self.subjects = {}        # 과목(시트) 이름 → (records, warnings)
        self.current = None       # 지금 고른 과목
        self.records = []         # 지금 고른 과목의 [(번호, 평어)]
        self.confirmed_set = set()  # 내용 확인을 마친 과목들
        self.row_tags = {}        # 과목 → {번호: 'done'/'fail'}
        self.next_start = {}      # 과목 → 다음에 시작할 번호
        self.run_subject = None
        self.run_total = 0
        self.run_done = 0
        self.running = False
        self.stop_event = threading.Event()
        self.stop_reason = ""
        self.msgq = queue.Queue()
        self.target_hwnd = None
        self.file_path = ""
        self.dbg_path = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "진단기록.txt")
        self.subj_names = []
        self.cur_warnings = []
        self.cur_warn_nums = set()
        self.run_nums = []

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("Treeview", font=(FONT, 10), rowheight=30, background="#FFFFFF",
                        fieldbackground="#FFFFFF", foreground=COL["text"], borderwidth=0)
        style.map("Treeview", background=[("selected", "#DCE7FB")], foreground=[("selected", COL["text"])])
        style.configure("Treeview.Heading", font=(FONT, 9, "bold"), background=COL["head"],
                        foreground=COL["sub"], relief="flat", borderwidth=0, padding=(4, 6))
        style.map("Treeview.Heading", background=[("active", COL["head"])])
        style.configure("Run.Horizontal.TProgressbar", troughcolor="#E5E9F0", background=COL["primary"],
                        bordercolor="#E5E9F0", lightcolor=COL["primary"], darkcolor=COL["primary"], thickness=8)
        style.configure("TSpinbox", arrowsize=12, padding=(6, 3))
        style.configure("Vertical.TScrollbar", troughcolor="#FFFFFF", bordercolor="#FFFFFF",
                        background="#D5DCE6", arrowcolor=COL["muted"])

        self._build_header()
        self._build_steps()
        self._build_banner()       # 맨 아래부터 쌓아야 본문이 남는 공간을 채운다
        self._build_run_panel()
        self._build_body()

        root.bind("<Escape>", lambda e: self.on_stop())
        self.update_steps()
        root.after(200, self.poll)

    # ------------------------------------------------ 화면 만들기
    def _build_header(self):
        h = tk.Frame(self.root, bg=COL["navy"], padx=24, pady=14)
        h.pack(fill="x")
        left = tk.Frame(h, bg=COL["navy"])
        left.pack(side="left")
        tk.Label(left, text=APP_TITLE, bg=COL["navy"], fg="#FFFFFF", font=(FONT, 15, "bold")).pack(anchor="w")
        tk.Label(left, text="엑셀 평어를 NEIS 입력칸에 차례로 붙여넣습니다", bg=COL["navy"],
                 fg=COL["navy_sub"], font=(FONT, 9)).pack(anchor="w")
        right = tk.Frame(h, bg=COL["navy"])
        right.pack(side="right")
        self.file_lbl = tk.Label(right, text="📄  불러온 파일 없음", bg=COL["navy_chip"], fg="#FFFFFF",
                                 font=(FONT, 9, "bold"), padx=10, pady=5)
        self.file_lbl.pack(side="left", padx=(0, 8))
        FlatButton(right, "양식 내보내기", self.on_export, "ondark").pack(side="left", padx=(0, 8))
        FlatButton(right, "파일 불러오기", self.on_load, "light").pack(side="left")

    def _build_steps(self):
        bar = tk.Frame(self.root, bg=COL["card"], padx=24, pady=10)
        bar.pack(fill="x")
        tk.Frame(self.root, bg=COL["border"], height=1).pack(fill="x")
        self.step_widgets = []
        names = ["파일 불러오기", "과목별 내용 확인", "범위·설정", "붙여넣기"]
        for i, name in enumerate(names):
            dot = tk.Canvas(bar, width=22, height=22, bg=COL["card"], highlightthickness=0)
            dot.pack(side="left")
            lbl = tk.Label(bar, text=name, bg=COL["card"], font=(FONT, 10, "bold"))
            lbl.pack(side="left", padx=(6, 10))
            line = None
            if i < len(names) - 1:
                line = tk.Canvas(bar, width=36, height=2, bg=COL["border"], highlightthickness=0)
                line.pack(side="left", padx=(0, 10))
            self.step_widgets.append((dot, lbl, line, i + 1))

    def update_steps(self):
        if self.running:
            cur = 4
        elif self.current and self.current in self.confirmed_set:
            cur = 3
        elif self.subjects:
            cur = 2
        else:
            cur = 1
        for dot, lbl, line, n in self.step_widgets:
            state = "done" if n < cur else "cur" if n == cur else "todo"
            fill = {"done": COL["green"], "cur": COL["primary"], "todo": "#E5E9F0"}[state]
            dot.delete("all")
            dot.create_oval(1, 1, 21, 21, fill=fill, outline=fill)
            dot.create_text(11, 11, text="✓" if state == "done" else str(n),
                            fill=COL["muted"] if state == "todo" else "#FFFFFF", font=(FONT, 9, "bold"))
            lbl.config(fg=COL["faint"] if state == "todo" else COL["text"],
                       font=(FONT, 10, "bold" if state == "cur" else "normal"))
            if line is not None:
                line.config(bg=COL["green"] if state == "done" else COL["border"])

    def _build_body(self):
        body = tk.Frame(self.root, bg=COL["bg"], padx=24, pady=14)
        body.pack(fill="both", expand=True)

        # 과목 목록
        side = card(body, width=220)
        side.pack(side="left", fill="y", padx=(0, 14))
        side.pack_propagate(False)
        sh = tk.Frame(side, bg=COL["card"], padx=14, pady=12)
        sh.pack(fill="x")
        tk.Label(sh, text="과목", bg=COL["card"], fg=COL["text"], font=(FONT, 11, "bold")).pack(side="left")
        self.subj_count_lbl = tk.Label(sh, text="", bg=COL["card"], fg=COL["muted"], font=(FONT, 9))
        self.subj_count_lbl.pack(side="right")
        self.subj_box = tk.Frame(side, bg=COL["card"], padx=10)
        self.subj_box.pack(fill="both", expand=True)
        tk.Label(side, text="시트 이름이 곧 과목 이름이에요", bg=COL["card"], fg=COL["faint"],
                 font=(FONT, 8)).pack(side="bottom", anchor="w", padx=14, pady=10)
        self.subj_empty = tk.Label(self.subj_box, text="[파일 불러오기]로\n평어 파일을 열어 주세요",
                                   bg=COL["card"], fg=COL["faint"], font=(FONT, 9), justify="left")
        self.subj_empty.pack(anchor="w", padx=4, pady=6)

        # 평어 표
        main = card(body)
        main.pack(side="left", fill="both", expand=True)
        self.content_head = tk.Frame(main, bg=COL["card"], padx=16, pady=12)
        self.content_head.pack(fill="x")
        self.subj_title = tk.Label(self.content_head, text="평어 파일을 불러오세요", bg=COL["card"],
                                   fg=COL["text"], font=(FONT, 13, "bold"))
        self.subj_title.pack(side="left")
        self.head_badges = tk.Frame(self.content_head, bg=COL["card"])
        self.head_badges.pack(side="left", padx=(10, 0))

        foot = tk.Frame(main, bg=COL["card"], padx=16, pady=10)
        foot.pack(side="bottom", fill="x")
        tk.Frame(main, bg=COL["border"], height=1).pack(side="bottom", fill="x")
        tk.Label(foot, text="행을 두 번 누르면 평어 전체를 볼 수 있어요", bg=COL["card"],
                 fg=COL["muted"], font=(FONT, 9)).pack(side="left")
        self.confirm_btn = FlatButton(foot, "내용 확인 완료", self.on_confirm, "primary")
        self.confirm_btn.pack(side="right")
        self.confirm_btn.set_enabled(False)

        tbl = tk.Frame(main, bg=COL["card"])
        tbl.pack(fill="both", expand=True)
        cols = ("num", "status", "chars", "bytes", "text")
        self.tree = ttk.Treeview(tbl, columns=cols, show="headings", selectmode="browse")
        for c, t, w, a in (("num", "번호", 56, "center"), ("status", "상태", 64, "center"),
                           ("chars", "글자", 56, "e"), ("bytes", "바이트", 66, "e"), ("text", "  평어", 560, "w")):
            self.tree.heading(c, text=t, anchor="w" if c == "text" else a)
            self.tree.column(c, width=w, minwidth=w if c != "text" else 200, anchor=a, stretch=(c == "text"))
        for tag, bg in ROW_BG.items():
            self.tree.tag_configure(tag, background=bg)
        sb = ttk.Scrollbar(tbl, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Double-1>", self.on_row_open)

    def _build_run_panel(self):
        wrap = tk.Frame(self.root, bg=COL["bg"], padx=24)
        wrap.pack(side="bottom", fill="x", pady=(0, 12))
        run = card(wrap, padx=20, pady=14)
        run.pack(fill="x")

        # 왼쪽: 범위와 설정
        s = tk.Frame(run, bg=COL["card"])
        s.pack(side="left", anchor="n")
        tk.Label(s, text="범위와 설정", bg=COL["card"], fg=COL["text"], font=(FONT, 11, "bold")).pack(anchor="w")
        r = tk.Frame(s, bg=COL["card"])
        r.pack(anchor="w", pady=(8, 6))
        self.from_var = tk.IntVar(value=1)
        self.to_var = tk.IntVar(value=1)
        self.tab_var = tk.IntVar(value=3)

        def lab(t):
            tk.Label(r, text=t, bg=COL["card"], fg=COL["sub"], font=(FONT, 10)).pack(side="left", padx=(0, 6))

        lab("시작")
        self.from_spin = ttk.Spinbox(r, from_=1, to=999, width=4, textvariable=self.from_var, font=(FONT, 10))
        self.from_spin.pack(side="left", padx=(0, 6))
        lab("번  ~")
        self.to_spin = ttk.Spinbox(r, from_=1, to=999, width=4, textvariable=self.to_var, font=(FONT, 10))
        self.to_spin.pack(side="left", padx=(0, 6))
        lab("번")
        tk.Frame(r, bg=COL["border"], width=1, height=20).pack(side="left", padx=(6, 12))
        lab("TAB")
        ttk.Spinbox(r, from_=1, to=20, width=3, textvariable=self.tab_var, font=(FONT, 10)).pack(side="left", padx=(0, 6))
        lab("회")

        self.ask_var = tk.BooleanVar(value=True)
        self.check_var = tk.BooleanVar(value=True)
        self.overwrite_var = tk.BooleanVar(value=False)
        for text, var in ((f"{BATCH_SIZE}명마다 '계속할까요?' 묻기", self.ask_var),
                          ("입력칸 검사 (권장: 입력칸이 아니거나 다른 칸이면 멈춤)", self.check_var),
                          ("내용이 있는 칸은 지우고 붙여넣기 (끄면: 그 칸에서 멈춤)", self.overwrite_var)):
            tk.Checkbutton(s, text=text, variable=var, bg=COL["card"], fg=COL["text"], font=(FONT, 10),
                           activebackground=COL["card"], selectcolor="#FFFFFF", anchor="w",
                           highlightthickness=0, bd=0, padx=0, pady=2, cursor="hand2").pack(anchor="w")

        tk.Frame(run, bg=COL["border"], width=1).pack(side="left", fill="y", padx=22)

        # 오른쪽: 실행
        a = tk.Frame(run, bg=COL["card"])
        a.pack(side="left", fill="both", expand=True)
        tg = tk.Frame(a, bg=COL["head"], padx=12, pady=7)
        tg.pack(fill="x")
        self.target_dot = tk.Canvas(tg, width=10, height=10, bg=COL["head"], highlightthickness=0)
        self.target_dot.pack(side="left", padx=(0, 8))
        tk.Label(tg, text="대상 창", bg=COL["head"], fg=COL["sub"], font=(FONT, 9, "bold")).pack(side="left", padx=(0, 8))
        self.target_lbl = tk.Label(tg, text="NEIS 입력칸을 클릭하면 여기에 창 이름이 나와요", bg=COL["head"],
                                   fg=COL["text"], font=(FONT, 9), anchor="w")
        self.target_lbl.pack(side="left", fill="x", expand=True)
        self._paint_target_dot(False)

        pr = tk.Frame(a, bg=COL["card"])
        pr.pack(fill="x", pady=(12, 4))
        self.status_lbl = tk.Label(pr, text="파일을 불러오세요.", bg=COL["card"], fg=COL["navy"],
                                   font=(FONT, 11, "bold"), anchor="w")
        self.status_lbl.pack(side="left", fill="x", expand=True)
        self.count_lbl = tk.Label(pr, text="", bg=COL["card"], fg=COL["muted"], font=(FONT, 10, "bold"))
        self.count_lbl.pack(side="right")
        self.progress = ttk.Progressbar(a, style="Run.Horizontal.TProgressbar", mode="determinate", maximum=1)
        self.progress.pack(fill="x", pady=(0, 12))

        br = tk.Frame(a, bg=COL["card"])
        br.pack(anchor="w")
        self.start_btn = FlatButton(br, "▶  시작", self.on_start, "primary", big=True)
        self.start_btn.pack(side="left", padx=(0, 10))
        self.stop_btn = FlatButton(br, "■  중지 (ESC)", self.on_stop, "danger", big=True)
        self.stop_btn.pack(side="left")
        self.start_btn.set_enabled(False)
        self.stop_btn.set_enabled(False)

    def _build_banner(self):
        ban = tk.Frame(self.root, bg="#FFF7E0", padx=24, pady=8)
        ban.pack(side="bottom", fill="x")
        tk.Label(ban, text="⚠  멈추기: ESC 키 또는 마우스를 화면 모서리로   ·   "
                           "NEIS 교과(목)가 고른 과목과 같은지 꼭 확인하세요",
                 bg="#FFF7E0", fg="#8A5A00", font=(FONT, 9, "bold")).pack(anchor="w")
        tk.Frame(self.root, bg="#F5DFA0", height=1).pack(side="bottom", fill="x")

    def _paint_target_dot(self, ok):
        c = COL["green"] if ok else COL["disabled"]
        self.target_dot.delete("all")
        self.target_dot.create_oval(1, 1, 9, 9, fill=c, outline=c)

    def set_progress(self, done, total):
        self.progress.config(maximum=max(total, 1), value=done)
        self.count_lbl.config(text=f"{done} / {total}" if total else "")

    # ------------------------------------------------ 주기적 확인 (대상 창 추적·작업 메시지)
    def poll(self):
        if not self.running:
            h = foreground()
            if h and window_pid(h) != MY_PID:
                if h != self.target_hwnd:
                    self.target_hwnd = h
                    t = window_title(h) or "(제목 없음)"
                    self.target_lbl.config(text=t[:80])
                    self._paint_target_dot(True)
        try:
            while True:
                kind, data = self.msgq.get_nowait()
                if kind == "status":
                    self.status_lbl.config(text=data)
                elif kind == "row":
                    num, tag = data
                    self.row_tags.setdefault(self.run_subject, {})[num] = tag
                    changed = [num]
                    if tag == "done":
                        self.run_done += 1
                        self.set_progress(self.run_done, self.run_total)
                        self.refresh_subject_list()
                        i = self.run_nums.index(num) if num in self.run_nums else -1
                        if 0 <= i < len(self.run_nums) - 1:  # 다음 학생 표시
                            nxt = self.run_nums[i + 1]
                            self.row_tags[self.run_subject][nxt] = "next"
                            changed.append(nxt)
                    if self.current == self.run_subject:
                        for n in changed:
                            self._paint_row(n)
                        if self.tree.exists(str(num)):
                            self.tree.see(str(num))
                elif kind == "ask":
                    self.show_ask_dialog(*data)
                elif kind == "finish":
                    self.finish(data)
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    # ------------------------------------------------ 파일
    def on_export(self):
        path = filedialog.asksaveasfilename(
            title="양식 저장", defaultextension=".xlsx", initialfile="평어_입력양식.xlsx",
            filetypes=[("엑셀 파일", "*.xlsx")])
        if not path:
            return
        try:
            export_template(path)
        except PermissionError:
            messagebox.showerror(APP_TITLE, "저장하지 못했습니다. 같은 이름의 파일이 엑셀에 열려 있으면 닫고 다시 해 주세요.")
            return
        if messagebox.askyesno(APP_TITLE, f"양식을 저장했습니다.\n{path}\n\n지금 엑셀로 열까요?"):
            os.startfile(path)

    def on_load(self):
        if self.running:
            return
        path = filedialog.askopenfilename(
            title="평어 파일 불러오기",
            filetypes=[("엑셀 또는 CSV", "*.xlsx *.xlsm *.csv"), ("모든 파일", "*.*")])
        if not path:
            return
        try:
            subjects, problems = load_file(path)
        except PermissionError:
            messagebox.showerror(APP_TITLE, "파일을 열 수 없습니다. 엑셀에서 파일을 닫고 다시 해 주세요.")
            return
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"파일을 읽지 못했습니다.\n\n{e}")
            return
        bad = [(n, r) for n, r in problems if r != "비어 있음"]
        empty = [n for n, r in problems if r == "비어 있음"]
        if not subjects:
            msg = "평어가 들어 있는 시트가 없습니다."
            if bad:
                msg += "\n\n" + "\n".join(f"· {n}: {r}" for n, r in bad)
            messagebox.showerror(APP_TITLE, msg)
            return
        self.subjects = subjects
        self.file_path = path
        self.confirmed_set = set()
        self.row_tags = {}
        self.next_start = {}
        self.file_lbl.config(text="📄  " + os.path.basename(path))
        self.subj_names = list(subjects)
        self.show_subject(self.subj_names[0])

        info = f"불러온 과목 {len(subjects)}개: " + ", ".join(f"{n}({len(r)}명)" for n, (r, _) in subjects.items())
        if empty:
            info += f"\n\n비어 있어서 뺀 시트: {', '.join(empty)}"
        if bad:
            info += "\n\n고쳐야 해서 불러오지 못한 시트:\n" + "\n".join(f"· {n}: {r}" for n, r in bad)
            messagebox.showwarning(APP_TITLE, info)
        else:
            messagebox.showinfo(APP_TITLE, info + "\n\n과목마다 내용을 확인한 뒤 [내용 확인 완료]를 눌러 주세요.")

    def subject_state(self, name):
        """과목 목록에 붙일 (글자, 색)."""
        recs = self.subjects[name][0]
        tags = self.row_tags.get(name, {})
        done = sum(1 for n, _ in recs if tags.get(n) == "done")
        if done and done >= len(recs):
            return f"완료 {done}/{len(recs)}", "blue"
        if done:
            return f"진행 {done}/{len(recs)}", "blue"
        if name in self.confirmed_set:
            return "확인 ✓", "green"
        return "확인 필요", "amber"

    def refresh_subject_list(self):
        for w in self.subj_box.winfo_children():
            w.destroy()
        self.subj_count_lbl.config(text=f"시트 {len(self.subj_names)}개" if self.subj_names else "")
        for name in self.subj_names:
            sel = name == self.current
            bg = COL["primary_soft"] if sel else COL["card"]
            item = tk.Frame(self.subj_box, bg=bg, padx=10, pady=6, cursor="hand2",
                            highlightthickness=1, highlightbackground=COL["primary"] if sel else COL["card"])
            item.pack(fill="x", pady=2)
            txt = tk.Frame(item, bg=bg)
            txt.pack(side="left")
            n1 = tk.Label(txt, text=name, bg=bg, fg=COL["text"], font=(FONT, 11, "bold"), anchor="w")
            n1.pack(anchor="w")
            n2 = tk.Label(txt, text=f"{len(self.subjects[name][0])}명", bg=bg, fg=COL["muted"], font=(FONT, 8))
            n2.pack(anchor="w")
            label, tone = self.subject_state(name)
            b = badge(item, label, tone)
            b.pack(side="right")
            for w in (item, txt, n1, n2, b):
                w.bind("<Button-1>", lambda e, nm=name: self.on_subject_click(nm))

    def on_subject_click(self, name):
        if self.running or name == self.current:
            return
        self.show_subject(name)

    def _paint_row(self, num):
        iid = str(num)
        if not self.tree.exists(iid):
            return
        tag = self.row_tags.get(self.current, {}).get(num, "")
        if not tag and num in self.cur_warn_nums:
            tag = "warn"
        vals = list(self.tree.item(iid, "values"))
        vals[1] = STATUS_TEXT.get(tag, "대기")
        self.tree.item(iid, values=vals, tags=(tag,) if tag else ())

    def show_subject(self, name):
        self.current = name
        records, warnings = self.subjects[name]
        self.records = records
        self.cur_warnings = warnings
        self.cur_warn_nums = {int(m.group(1)) for w in warnings for m in [re.match(r"(\d+)번:", w)] if m}
        self.tree.delete(*self.tree.get_children())
        for num, text in records:
            preview = "  " + text.replace("\n", " ⏎ ")
            self.tree.insert("", "end", iid=str(num),
                             values=(num, "대기", len(text), neis_bytes(text), preview[:160]))
            self._paint_row(num)

        nums = [n for n, _ in records]
        gaps = sorted(set(range(nums[0], nums[-1] + 1)) - set(nums))
        self.subj_title.config(text=name)
        for w in self.head_badges.winfo_children():
            w.destroy()
        badge(self.head_badges, f"{len(records)}명").pack(side="left", padx=(0, 6))
        badge(self.head_badges, f"번호 {nums[0]}~{nums[-1]}").pack(side="left", padx=(0, 6))
        if gaps:
            g = ", ".join(map(str, gaps[:6])) + (" …" if len(gaps) > 6 else "")
            badge(self.head_badges, f"빠진 번호 {g}", "amber").pack(side="left", padx=(0, 6))
        if warnings:
            wb = badge(self.head_badges, f"주의 {len(warnings)}건 · {warnings[0][:18]}  (누르면 전체)", "amber")
            wb.config(cursor="hand2")
            wb.bind("<Button-1>", lambda e: messagebox.showinfo(
                APP_TITLE, f"[{name}] 주의할 점\n\n" + "\n".join(f"· {w}" for w in warnings)))
            wb.pack(side="left")

        self.from_var.set(self.next_start.get(name, nums[0]))
        self.to_var.set(nums[-1])
        if name in self.confirmed_set:
            self.confirm_btn.config(text="✓ 내용 확인 완료")
            self.confirm_btn.set_kind("success")
            self.confirm_btn.set_enabled(True)
            self.confirm_btn.set_static(True)
            self.start_btn.set_enabled(True)
            self.status_lbl.config(text=f"NEIS 교과를 '{name}'(으)로 바꾸고 시작 학생 칸을 클릭한 뒤 [시작]")
        else:
            self.confirm_btn.config(text="내용 확인 완료")
            self.confirm_btn.set_kind("primary")
            self.confirm_btn.set_enabled(True)
            self.confirm_btn.set_static(False)
            self.start_btn.set_enabled(False)
            self.status_lbl.config(text=f"'{name}' 표의 내용을 확인해 주세요.")
        self.set_progress(0, 0)
        self.refresh_subject_list()
        self.update_steps()

    def on_row_open(self, _e):
        sel = self.tree.selection()
        if not sel:
            return
        num = int(sel[0])
        text = dict(self.records).get(num, "")
        win = tk.Toplevel(self.root)
        win.title(f"[{self.current}] {num}번 평어 ({len(text)}자, {neis_bytes(text)}바이트)")
        win.geometry("640x320")
        win.configure(bg=COL["bg"])
        t = tk.Text(win, wrap="word", font=(FONT, 11), relief="flat", padx=12, pady=10,
                    highlightthickness=1, highlightbackground=COL["border"])
        t.insert("1.0", text)
        t.config(state="disabled")
        t.pack(fill="both", expand=True, padx=12, pady=12)

    def on_confirm(self):
        if not self.records or self.current in self.confirmed_set:
            return
        n = len(self.records)
        first, last = self.records[0], self.records[-1]
        ok = messagebox.askyesno(
            APP_TITLE,
            f"불러온 내용이 맞습니까?\n\n"
            f"파일: {os.path.basename(self.file_path)}\n"
            f"과목(시트): {self.current}\n"
            f"학생 수: {n}명 (번호 {first[0]}~{last[0]})\n\n"
            f"[{first[0]}번] {first[1][:60]}{'…' if len(first[1]) > 60 else ''}\n\n"
            f"[{last[0]}번] {last[1][:60]}{'…' if len(last[1]) > 60 else ''}")
        if not ok:
            return
        self.confirmed_set.add(self.current)
        self.show_subject(self.current)

    # ------------------------------------------------ 실행
    def on_start(self):
        if self.running or self.current not in self.confirmed_set:
            return
        try:
            a, b, tabs = int(self.from_var.get()), int(self.to_var.get()), int(self.tab_var.get())
        except (tk.TclError, ValueError):
            messagebox.showerror(APP_TITLE, "시작 번호, 끝 번호, TAB 횟수는 숫자로 입력해 주세요.")
            return
        if a > b:
            messagebox.showerror(APP_TITLE, "시작 번호가 끝 번호보다 큽니다.")
            return
        if tabs < 1:
            messagebox.showerror(APP_TITLE, "TAB 횟수는 1 이상이어야 합니다.")
            return
        rows = [(n, t) for n, t in self.records if a <= n <= b]
        if not rows:
            messagebox.showerror(APP_TITLE, f"{a}번~{b}번 사이에 평어가 없습니다.")
            return
        have = {n for n, _ in rows}
        gaps = [n for n in range(rows[0][0], rows[-1][0] + 1) if n not in have]
        if gaps:
            if not messagebox.askyesno(
                    APP_TITLE,
                    f"범위 안에 파일에 없는 번호가 있습니다: {', '.join(map(str, gaps[:20]))}\n\n"
                    "이 번호의 학생이 NEIS 화면에 있다면 그 뒤 학생들의 평어가 한 칸씩 밀려 들어갑니다.\n"
                    "(NEIS에도 없는 학생이라면 괜찮습니다.)\n\n그래도 계속할까요?", icon="warning"):
                return
        if not self.target_hwnd or not user32.IsWindow(self.target_hwnd):
            messagebox.showerror(APP_TITLE, "NEIS 창을 찾지 못했습니다.\nNEIS 입력칸을 한 번 클릭한 뒤 다시 [시작]을 누르세요.")
            return
        title = window_title(self.target_hwnd) or "(제목 없음)"
        if not messagebox.askokcancel(
                APP_TITLE,
                f"[{self.current}] {rows[0][0]}번 ~ {rows[-1][0]}번 ({len(rows)}명)을 붙여넣습니다.\n\n"
                f"※ NEIS 화면의 교과(목)가 '{self.current}'인지 꼭 확인하세요.\n\n"
                f"대상 창: {title[:80]}\n"
                f"현재 칸 = {rows[0][0]}번 학생 칸이어야 합니다.\n\n"
                f"[확인]을 누르면 {START_DELAY}초 뒤 시작합니다.\n멈추려면 ESC 또는 마우스를 화면 모서리로!"):
            return

        self.run_subject = self.current
        tags = self.row_tags.setdefault(self.current, {})
        for n, _ in rows:
            tags.pop(n, None)
        tags[rows[0][0]] = "next"
        for n, _ in rows:
            self._paint_row(n)
        self.run_nums = [n for n, _ in rows]
        self.run_total, self.run_done = len(rows), 0
        self.set_progress(0, len(rows))
        self.running = True
        self.stop_event.clear()
        self.stop_reason = ""
        self.start_btn.set_enabled(False)
        self.stop_btn.set_enabled(True)
        self.update_steps()
        opts = dict(tabs=tabs, ask=self.ask_var.get(), check=self.check_var.get(),
                    overwrite=self.overwrite_var.get(), target=self.target_hwnd)
        threading.Thread(target=self.watchdog, daemon=True).start()
        threading.Thread(target=self.worker, args=(rows, opts), daemon=True).start()

    def on_stop(self):
        if self.running:
            self.request_stop("중지 버튼/ESC")

    def request_stop(self, reason):
        if not self.stop_event.is_set():
            self.stop_reason = reason
            self.stop_event.set()

    def watchdog(self):
        esc_pressed()  # 이전 상태 비우기
        while self.running:
            if esc_pressed():
                self.request_stop("ESC 키")
            elif mouse_in_corner():
                self.request_stop("마우스가 화면 모서리로 이동")
            time.sleep(0.03)

    def check_stop(self):
        if self.stop_event.is_set():
            raise Abort(f"즉시 중지: {self.stop_reason}")

    def wait(self, sec):
        end = time.time() + sec
        while time.time() < end:
            self.check_stop()
            time.sleep(0.03)

    def status(self, text):
        self.msgq.put(("status", text))

    def ask_user(self, done_num, next_num, count):
        ev = threading.Event()
        box = {}
        self.msgq.put(("ask", (done_num, next_num, count, ev, box)))
        while not ev.wait(0.1):
            self.check_stop()
        return box.get("answer", "stop")

    def show_ask_dialog(self, done_num, next_num, count, ev, box):
        win = tk.Toplevel(self.root)
        win.title("계속할까요?")
        win.attributes("-topmost", True)
        win.resizable(False, False)

        def answer(a):
            box["answer"] = a
            win.destroy()
            ev.set()

        win.protocol("WM_DELETE_WINDOW", lambda: answer("stop"))
        ttk.Label(win, text=f"{done_num}번까지 붙여넣었습니다. (이번에 {count}명)\n\n"
                            f"다음은 {next_num}번 학생입니다. 계속할까요?",
                  font=("맑은 고딕", 11), justify="center").pack(padx=24, pady=(18, 12))
        fr = ttk.Frame(win)
        fr.pack(padx=16, pady=(0, 16))
        b = ttk.Button(fr, text=f"계속 (다음 {BATCH_SIZE}명)", command=lambda: answer("continue"))
        b.pack(side="left", padx=4)
        ttk.Button(fr, text="물어보지 않기 (끝까지)", command=lambda: answer("noask")).pack(side="left", padx=4)
        ttk.Button(fr, text="여기서 멈추기", command=lambda: answer("stop")).pack(side="left", padx=4)
        win.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - win.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - win.winfo_height()) // 2
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.lift()
        win.focus_force()
        b.focus_set()

    def check_field(self, ref, prev, prev_text, overwrite):
        """현재 포커스가 붙여넣어도 되는 입력칸인지 확인. 아니면 Abort."""
        f = get_focused_field()
        self.dbg(f"  현재 칸: {f.dump() if f else '없음'}")
        if ref is not None:
            self.dbg(f"  처음 칸: {ref.dump()}")
        if prev is not None:
            self.dbg(f"  이전 칸: {prev.dump()}  / 이전 평어={prev_text[:40]!r}")
        if f is None:
            raise Abort("현재 위치에서 입력칸을 찾지 못했습니다.")
        if not f.editable:
            raise Abort(f"현재 위치가 입력칸이 아닙니다 ({f.describe()}).")
        if f.width <= 0 or f.height <= 0:
            raise Abort("현재 입력칸이 화면에 보이지 않습니다.")
        if ref is not None:
            if f.type != ref.type or f.cls != ref.cls:
                raise Abort(f"처음 칸과 다른 종류의 입력칸입니다 ({f.describe()}).")
            tol_w = max(12, ref.width * 0.15)
            if abs(f.width - ref.width) > tol_w or abs(f.left - ref.left) > 25:
                raise Abort("처음 칸과 다른 위치(다른 열)의 입력칸입니다.")
        if prev is not None:
            # NEIS 표는 입력칸 하나를 줄마다 옮겨 쓰기 때문에 '같은 요소인지'로는 판단할 수 없다.
            # 위치가 바뀌었거나, 칸 내용이 방금 붙여넣은 평어와 다르면 다음 칸으로 넘어간 것으로 본다.
            # (높이는 붙여넣은 뒤 자동으로 늘어날 수 있어 비교하지 않음)
            moved_pos = (abs(f.left - prev.left) > 2 or abs(f.top - prev.top) > 2
                         or abs(f.width - prev.width) > 2)
            moved_val = norm(f.value) != norm(prev_text)
            self.dbg(f"  판단: 위치바뀜={moved_pos} 내용다름={moved_val}")
            if not moved_pos and not moved_val:
                raise Abort("TAB을 눌렀는데 다음 칸으로 넘어가지 않았습니다.")
            # 칸 이름에 줄 번호가 있으면(NEIS) 바로 다음 줄인지 확인
            if prev.row is not None:
                if f.row is None:
                    raise Abort(f"칸의 줄 번호를 읽을 수 없습니다 ({f.describe()}).")
                if f.row != prev.row + 1:
                    raise Abort(f"다음 줄이 아닙니다: {prev.row}행 다음에 {f.row}행으로 이동했습니다.")
        if norm(f.value) and not overwrite:
            raise Abort("이 칸에 이미 내용이 있습니다. (덮어쓰려면 '지우고 붙여넣기'를 켜세요)")
        return f

    def dbg(self, msg):
        """진단기록.txt에 한 줄 남긴다 (실행할 때마다 새로 씀)."""
        try:
            with open(self.dbg_path, "a", encoding="utf-8") as f:
                f.write(f"{datetime.datetime.now():%H:%M:%S.%f}"[:-3] + f"  {msg}\n")
        except Exception:
            pass

    def set_clipboard(self, text):
        for _ in range(5):
            try:
                pyperclip.copy(text)
                if pyperclip.paste() == text:
                    return
            except Exception:
                pass
            time.sleep(0.15)
        raise Abort("클립보드에 복사하지 못했습니다.")

    def worker(self, rows, o):
        done = []
        reason = "끝까지 완료"
        failed_num = None
        self.dbg_path = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "진단기록.txt")
        try:
            with open(self.dbg_path, "w", encoding="utf-8") as f:
                f.write(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] 진단기록\n")
        except Exception:
            pass
        self.dbg(f"과목 {self.run_subject}, 범위 {rows[0][0]}~{rows[-1][0]} ({len(rows)}명), 설정={ {k: v for k, v in o.items() if k != 'target'} }")
        self.dbg(f"대상 창: {window_title(o['target'])!r}")
        try:
            old_clip = pyperclip.paste()
        except Exception:
            old_clip = None
        try:
            with auto.UIAutomationInitializerInThread(debug=False):
                for s in range(START_DELAY, 0, -1):
                    self.status(f"{s}초 뒤 시작합니다…  (ESC: 중지)")
                    self.wait(1)
                h = foreground()  # 카운트다운 중에 NEIS 칸을 다시 클릭했다면 그 창을 대상으로
                if h and window_pid(h) != MY_PID:
                    o["target"] = h
                if not bring_to_front(o["target"]):
                    raise Abort("NEIS 창을 앞으로 가져오지 못했습니다. NEIS 입력칸을 클릭한 뒤 다시 시작하세요.")
                self.wait(0.4)

                ask = o["ask"]
                ref = prev = None
                prev_text = ""
                since_ask = 0
                for i, (num, text) in enumerate(rows):
                    self.check_stop()
                    failed_num = num
                    if foreground() != o["target"]:
                        raise Abort("NEIS 창이 아닌 다른 창이 앞에 있습니다.")
                    self.status(f"{num}번 붙여넣는 중…  ({i + 1}/{len(rows)})")
                    self.dbg(f"--- {num}번 시작 (앞 창: {window_title(foreground())[:40]!r})")

                    field = None
                    if o["check"]:
                        field = self.check_field(ref, prev, prev_text, o["overwrite"])
                        if ref is None:
                            ref = field
                    self.check_stop()

                    self.set_clipboard(text)
                    self.check_stop()
                    if o["overwrite"]:
                        ctrl(VK_A)
                        time.sleep(0.1)
                    ctrl(VK_V)
                    self.wait(0.4)

                    if o["check"]:
                        val = None
                        for _ in range(4):
                            val = read_value(field)
                            if val is not None and norm(val) == norm(text):
                                break
                            time.sleep(0.25)
                        self.dbg(f"  붙여넣은 뒤 내용={(val[:40] if val else val)!r} / 평어={text[:40]!r}")
                        if val is None or norm(val) != norm(text):
                            raise Abort("붙여넣은 뒤 칸의 내용이 평어와 다릅니다. (글자 수 제한 또는 붙여넣기 실패)")

                    done.append(num)
                    failed_num = None
                    since_ask += 1
                    self.msgq.put(("row", (num, "done")))
                    prev = field
                    prev_text = text

                    if i == len(rows) - 1:
                        break
                    if field is not None and field.is_last_row:
                        reason = (f"NEIS 표의 마지막 학생({field.row}행)까지 입력했습니다. "
                                  f"파일에는 {len(rows) - i - 1}명이 더 있습니다.")
                        break
                    for _ in range(o["tabs"]):
                        self.check_stop()
                        press(VK_TAB)
                        time.sleep(0.12)
                    self.wait(AFTER_TAB_WAIT)
                    self.dbg(f"  TAB {o['tabs']}회 누름")

                    if ask and since_ask >= BATCH_SIZE:
                        self.status(f"{num}번까지 완료 — 계속할지 선택하세요.")
                        ans = self.ask_user(num, rows[i + 1][0], since_ask)
                        since_ask = 0
                        if ans == "stop":
                            reason = "사용자가 '여기서 멈추기'를 선택"
                            break
                        if ans == "noask":
                            ask = False
                        if not bring_to_front(o["target"]):
                            raise Abort("NEIS 창으로 돌아가지 못했습니다.")
                        self.wait(0.6)
        except Abort as e:
            reason = str(e)
        except Exception as e:  # 예상 못한 오류도 결과는 알려 준다
            reason = f"오류: {e!r}"
        finally:
            if old_clip is not None:
                try:
                    pyperclip.copy(old_clip)
                except Exception:
                    pass
        self.dbg(f"종료: {reason} / 완료 번호={done}")
        if failed_num is not None and reason != "끝까지 완료":
            self.msgq.put(("row", (failed_num, "fail")))
        self.msgq.put(("finish", dict(done=done, reason=reason, rows=rows, failed=failed_num)))

    def finish(self, d):
        self.running = False
        self.start_btn.set_enabled(True)
        self.stop_btn.set_enabled(False)
        tags = self.row_tags.get(self.run_subject, {})
        for n in [n for n, t in tags.items() if t == "next"]:
            tags.pop(n)
            if self.current == self.run_subject:
                self._paint_row(n)
        self.refresh_subject_list()
        self.update_steps()
        done, rows = d["done"], d["rows"]
        if done:
            last = done[-1]
            head = f"[{self.run_subject}] {done[0]}번 ~ {last}번까지 {len(done)}명 붙여넣었습니다."
        else:
            last = None
            head = f"[{self.run_subject}] 붙여넣은 학생이 없습니다."
        remaining = [n for n, _ in rows if n not in set(done)]
        msg = head + f"\n\n멈춘 이유: {d['reason']}"
        if remaining:
            msg += f"\n남은 학생: {remaining[0]}번부터 {len(remaining)}명"
            self.next_start[self.run_subject] = remaining[0]
            if self.current == self.run_subject:
                self.from_var.set(remaining[0])
        else:
            self.next_start.pop(self.run_subject, None)
        msg += "\n\nNEIS 화면에서 내용을 확인하고 꼭 [저장]하세요."
        if not (d["reason"] == "끝까지 완료" or d["reason"].startswith("NEIS 표의 마지막")):
            msg += f"\n\n자세한 과정은 '진단기록.txt'에 남겼습니다.\n({self.dbg_path})"
        self.status_lbl.config(text=head)
        self.write_log(head, d["reason"])
        root_top = self.root
        root_top.lift()
        root_top.attributes("-topmost", True)
        root_top.after(300, lambda: root_top.attributes("-topmost", False))
        normal = d["reason"] == "끝까지 완료" or d["reason"].startswith("NEIS 표의 마지막")
        (messagebox.showinfo if normal else messagebox.showwarning)(APP_TITLE, msg)

    def write_log(self, head, reason):
        try:
            base = os.path.dirname(os.path.abspath(sys.argv[0]))
            with open(os.path.join(base, "붙여넣기_기록.txt"), "a", encoding="utf-8") as f:
                f.write(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] "
                        f"{os.path.basename(self.file_path)} [{self.run_subject}] | {head} | {reason}\n")
        except Exception:
            pass


def main():
    if sys.platform != "win32":
        print("이 프로그램은 Windows에서만 실행됩니다.")
        return
    if "--selftest" in sys.argv:  # 배포용 exe 점검: 구성요소와 입력칸 읽기 기능이 살아 있는지
        out = sys.argv[sys.argv.index("--selftest") + 1]
        lines = [f"missing={_missing}"]
        try:
            with auto.UIAutomationInitializerInThread(debug=False):
                f = get_focused_field(tries=1)
                lines.append("uia=ok " + (f.dump() if f else "none"))
            pyperclip.copy("테스트")
            lines.append(f"clipboard={pyperclip.paste() == '테스트'}")
        except Exception as e:
            lines.append(f"error={e!r}")
        with open(out, "w", encoding="utf-8") as fp:
            fp.write("\n".join(lines))
        return
    root = tk.Tk()
    if getattr(sys, "frozen", False):
        try:
            root.iconbitmap(default=sys.executable)  # exe 아이콘을 창 아이콘으로
        except tk.TclError:
            pass
    if _missing:
        root.withdraw()
        messagebox.showerror(
            APP_TITLE,
            "필요한 프로그램 구성요소가 설치되어 있지 않습니다:\n  " + ", ".join(_missing) +
            "\n\n'실행.bat'로 실행하면 자동으로 설치됩니다.\n또는 명령창에서:\n"
            "py -m pip install " + " ".join(_missing))
        return
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
