"""
core/mathtype_builder.py
------------------------
Chuyển đổi trực tiếp LaTeX ($...$, $$...$$) sang MathType 7.0 OLE Object (MTEF + WMF)
nhúng trực tiếp vào file Word (.docx) với tốc độ cao (~30-50ms/công thức, 100% in-memory).

Kiến trúc:
- Sử dụng trực tiếp 64-bit native MT6.dll + COM Server Equation.DSMT4 (MathType 7.0)
  thông qua ctypes & ole32 (không mở cửa sổ Word, không mở giao diện MathType, không đụng Clipboard).
- Đóng gói OLE Compound File hoàn toàn trong RAM (CreateILockBytesOnHGlobal + OleSave).
- Trích xuất ảnh preview WMF vector sắc nét (CF_METAFILEPICT + Aldus Placeable Header)
  cùng kích thước thực (width, height, baseline) chính xác đến 1/32 pt từ MTGetLastDimension.
"""

from __future__ import annotations

import ctypes
import os
import re
import struct
import sys
import threading
from dataclasses import dataclass
from typing import Callable, Dict, Optional, Tuple

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

# ---------------------------------------------------------------------------
# Constants & Paths
# ---------------------------------------------------------------------------
_DEFAULT_DLL_PATHS = [
    r"C:\Program Files (x86)\MathType\System\64\MT6.dll",
    r"C:\Program Files\MathType\System\64\MT6.dll",
    r"C:\Program Files (x86)\MathType\System\MT6.dll",
]

CLSID_MATHTYPE7_STR = "{0002CE03-0000-0000-C000-000000000046}"
CLSID_MATHTYPE6_STR = "{0002CE02-0000-0000-C000-000000000046}"
IID_IUNKNOWN_STR = "{00000000-0000-0000-C000-000000000046}"
IID_IPERSISTSTORAGE_STR = "{0000010A-0000-0000-C000-000000000046}"
IID_IDATAOBJECT_STR = "{0000010E-0000-0000-C000-000000000046}"
IID_IOLEOBJECT_STR = "{00000112-0000-0000-C000-000000000046}"

STGM_CREATE = 0x00001000
STGM_READWRITE = 0x00000002
STGM_SHARE_EXCLUSIVE = 0x00000010

MTLANG_TEX_INPUT = 1
MTLANG_MATHML = 2
MTLANG_MTEF = 3

MTDIM_WIDTH = 1
MTDIM_HEIGHT = 2
MTDIM_BASELINE = 3

RT_OLE_OBJECT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
CT_OLE_OBJECT = "application/vnd.openxmlformats-officedocument.oleObject"
CT_WMF = "image/x-wmf"

# Global lock: MT6.dll + MathType COM LocalServer32 is single-threaded per session
_MT_LOCK = threading.Lock()


@dataclass(frozen=True)
class MathTypeEquation:
    """Kết quả biên dịch 1 công thức LaTeX sang MathType OLE + WMF."""
    ole_bytes: bytes
    wmf_bytes: bytes
    width_pt: float
    height_pt: float
    baseline_pt: float


# ---------------------------------------------------------------------------
# Win32 / COM ctypes structures
# ---------------------------------------------------------------------------
class _GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_ulong),
        ("Data2", ctypes.c_ushort),
        ("Data3", ctypes.c_ushort),
        ("Data4", ctypes.c_ubyte * 8),
    ]


class _FORMATETC(ctypes.Structure):
    _fields_ = [
        ("cfFormat", ctypes.c_ushort),
        ("ptd", ctypes.c_void_p),
        ("dwAspect", ctypes.c_ulong),
        ("lindex", ctypes.c_long),
        ("tymed", ctypes.c_ulong),
    ]


class _STGMEDIUM(ctypes.Structure):
    _fields_ = [
        ("tymed", ctypes.c_ulong),
        ("hGlobal", ctypes.c_void_p),
        ("pUnkForRelease", ctypes.c_void_p),
    ]


class _METAFILEPICT(ctypes.Structure):
    _fields_ = [
        ("mm", ctypes.c_long),
        ("xExt", ctypes.c_long),
        ("yExt", ctypes.c_long),
        ("hMF", ctypes.c_void_p),
    ]


def find_mathtype_dll() -> Optional[str]:
    """Tìm đường dẫn MT6.dll tương thích với kiến trúc Python hiện tại."""
    if sys.platform != "win32":
        return None
    is_64 = struct.calcsize("P") == 8
    candidates = (
        [
            r"C:\Program Files (x86)\MathType\System\64\MT6.dll",
            r"C:\Program Files\MathType\System\64\MT6.dll",
        ]
        if is_64
        else [
            r"C:\Program Files (x86)\MathType\System\32\MT6.dll",
            r"C:\Program Files (x86)\MathType\System\MT6.dll",
        ]
    )
    for path in candidates:
        if os.path.isfile(path):
            return path
    return None


def is_mathtype_available() -> bool:
    """Kiểm tra máy hiện tại có cài đặt MathType DLL tương thích không."""
    return find_mathtype_dll() is not None


def _com_call(ptr: ctypes.c_void_p, vtable_idx: int, restype, argtypes, *args):
    vtable = ctypes.cast(ptr, ctypes.POINTER(ctypes.c_void_p))[0]
    fn_ptr = ctypes.cast(vtable, ctypes.POINTER(ctypes.c_void_p))[vtable_idx]
    fn = ctypes.WINFUNCTYPE(restype, ctypes.c_void_p, *argtypes)(fn_ptr)
    return fn(ptr, *args)


def _make_placeable_wmf(raw_wmf: bytes, w_pt: float, h_pt: float) -> bytes:
    """Thêm Aldus Placeable Metafile Header (22 bytes) cho ảnh WMF chuẩn Word."""
    inch = 1440  # twips per inch (20 twips = 1 pt)
    right = max(1, min(32767, int(round(w_pt * 20.0))))
    bottom = max(1, min(32767, int(round(h_pt * 20.0))))
    hdr_no_csum = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, right, bottom, inch, 0)
    csum = 0
    for word in struct.unpack("<10H", hdr_no_csum):
        csum ^= word
    return hdr_no_csum + struct.pack("<H", csum) + raw_wmf


_MT_UNICODE_TO_LATEX = {
    "\u221e": r" \infty ",          # ∞
    "\u2264": r" \le ",             # ≤
    "\u2a7d": r" \le ",             # ⩽
    "\u2265": r" \ge ",             # ≥
    "\u2a7e": r" \ge ",             # ⩾
    "\u2260": r" \ne ",             # ≠
    "\u2248": r" \approx ",         # ≈
    "\u2261": r" \equiv ",          # ≡
    "\u00b1": r" \pm ",             # ±
    "\u2213": r" \mp ",             # ∓
    "\u00d7": r" \times ",          # ×
    "\u00f7": r" \div ",            # ÷
    "\u00b7": r" \cdot ",           # ·
    "\u22c5": r" \cdot ",           # ⋅
    "\u2219": r" \cdot ",           # ∙
    "\u2212": "-",                  # −
    "\u2013": "-",                  # –
    "\u2200": r" \forall ",         # ∀
    "\u2203": r" \exists ",         # ∃
    "\u2208": r" \in ",             # ∈
    "\u2209": r" \notin ",          # ∉
    "\u2282": r" \subset ",         # ⊂
    "\u2286": r" \subseteq ",       # ⊆
    "\u2283": r" \supset ",         # ⊃
    "\u2287": r" \supseteq ",       # ⊇
    "\u222a": r" \cup ",            # ∪
    "\u2229": r" \cap ",            # ∩
    "\u2205": r" \emptyset ",       # ∅
    "\u29f5": r" \setminus ",       # ⧵
    "\u2216": r" \setminus ",       # ∖
    "\u21d2": r" \Rightarrow ",     # ⇒
    "\u21d0": r" \Leftarrow ",      # ⇐
    "\u21d4": r" \Leftrightarrow ", # ⇔
    "\u2192": r" \rightarrow ",     # →
    "\u2190": r" \leftarrow ",      # ←
    "\u2194": r" \leftrightarrow ", # ↔
    "\u22a5": r" \perp ",           # ⊥
    "\u2225": r" \parallel ",       # ∥
    "\u2220": r" \angle ",          # ∠
    "\u2218": r" \circ ",           # ∘
    "\u00b0": r"^{\circ}",          # °
    "\u211d": r" \mathbb{R} ",      # ℝ
    "\u2124": r" \mathbb{Z} ",      # ℤ
    "\u2115": r" \mathbb{N} ",      # ℕ
    "\u211a": r" \mathbb{Q} ",      # ℚ
    "\u2102": r" \mathbb{C} ",      # ℂ
    "\u0394": r" \Delta ",          # Δ
    "\u03a3": r" \Sigma ",          # Σ
    "\u03a0": r" \Pi ",             # Π
    "\u03a9": r" \Omega ",          # Ω
    "\u03a6": r" \Phi ",            # Φ
    "\u03b1": r" \alpha ",          # α
    "\u03b2": r" \beta ",           # β
    "\u03b3": r" \gamma ",          # γ
    "\u03b4": r" \delta ",          # δ
    "\u03b5": r" \varepsilon ",     # ε
    "\u03f5": r" \epsilon ",        # ϵ
    "\u03b8": r" \theta ",          # θ
    "\u03bb": r" \lambda ",         # λ
    "\u03bc": r" \mu ",             # μ
    "\u03c0": r" \pi ",             # π
    "\u03c1": r" \rho ",            # ρ
    "\u03c3": r" \sigma ",          # σ
    "\u03c4": r" \tau ",            # τ
    "\u03c6": r" \varphi ",         # φ
    "\u03d5": r" \phi ",            # ϕ
    "\u03c9": r" \omega ",          # ω
    "\u2026": r" \ldots ",          # …
    "\u22ef": r" \cdots ",          # ⋯
    "\u2211": r" \sum ",            # ∑
    "\u222b": r" \int ",            # ∫
    "\u220f": r" \prod ",           # ∏
    "\u2202": r" \partial ",        # ∂
    "\u2032": "'",                  # ′
    "\u2033": "''",                 # ″
    "\u2019": "'",                  # ’
}


def _prepare_latex_for_mathtype(latex: str, is_display: bool = False) -> str:
    """
    Chuẩn hóa nhẹ chuỗi LaTeX trước khi nạp vào MathType TeX Input.
    Quy đổi 100% ký hiệu toán học Unicode (∞, ≤, ≥, ∀, ∈, ⇒, ⇔...) sang lệnh LaTeX ASCII
    vì bộ TeX Input của MathType 7 sẽ biến ký tự non-ASCII thành dấu '?'.
    """
    s = (latex or "").strip()
    # Bỏ delimiter $ / $$ / \( \) / \[ \] nếu caller truyền dư
    if s.startswith("$$") and s.endswith("$$") and len(s) > 4:
        s = s[2:-2].strip()
    elif s.startswith("$") and s.endswith("$") and len(s) > 2:
        s = s[1:-1].strip()
    elif s.startswith(r"\[") and s.endswith(r"\]") and len(s) > 4:
        s = s[2:-2].strip()
    elif s.startswith(r"\(") and s.endswith(r"\)") and len(s) > 4:
        s = s[2:-2].strip()

    # 1. Quy đổi toàn bộ ký hiệu toán học Unicode sang lệnh LaTeX ASCII chuẩn
    for ch, repl in _MT_UNICODE_TO_LATEX.items():
        if ch in s:
            s = s.replace(ch, repl)

    # 2. Chuẩn hóa một số lệnh LaTeX mở rộng mà bộ TeX Input của MathType 7 cần dạng chuẩn
    replacements = [
        (r"\dfrac", r"\frac"),
        (r"\tfrac", r"\frac"),
        (r"\leqslant", r"\le"),
        (r"\geqslant", r"\ge"),
        (r"\iff", r"\Leftrightarrow"),
        (r"\implies", r"\Rightarrow"),
        (r"\to", r"\rightarrow"),
    ]
    for old, new in replacements:
        if old in s and old != new:
            s = re.sub(re.escape(old) + r"(?![a-zA-Z])", lambda _: new, s)

    # 3. Vá \right đứng trần không có dấu ngoặc đóng theo sau (hay gặp từ OMML <m:d> hệ phương trình)
    s = re.sub(r"\\right(?=\s*(?:$|\\Rightarrow|\\Leftrightarrow|\\implies|,|;|\.))", r"\\right.", s)

    # Gọn khoảng trắng dư
    s = re.sub(r"[ \t]{2,}", " ", s).strip()

    if is_display:
        return f"\\[{s}\\]"
    return f"${s}$"


# ---------------------------------------------------------------------------
# MathTypeConverter (Context Manager)
# ---------------------------------------------------------------------------
class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", ctypes.c_ulong),
        ("cntUsage", ctypes.c_ulong),
        ("th32ProcessID", ctypes.c_ulong),
        ("th32DefaultHeapID", ctypes.c_void_p),
        ("th32ModuleID", ctypes.c_ulong),
        ("cntThreads", ctypes.c_ulong),
        ("th32ParentProcessID", ctypes.c_ulong),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", ctypes.c_ulong),
        ("szExeFile", ctypes.c_wchar * 260),
    ]


def _cleanup_headless_mathtype():
    """
    Dọn tiến trình nền MathType.exe / mathtypelib.exe bị kẹt (không có cửa sổ UI hiển thị)
    bằng Win32 API thuần (ctypes, < 5ms, không spawn PowerShell) để tránh CoCreateInstance treo.
    Tuyệt đối KHÔNG đóng nếu người dùng đang mở cửa sổ MathType để soạn thảo.
    """
    if sys.platform != "win32":
        return
    try:
        kernel32 = ctypes.windll.kernel32
        user32 = ctypes.windll.user32

        TH32CS_SNAPPROCESS = 0x00000002
        PROCESS_TERMINATE = 0x0001
        INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value

        kernel32.CreateToolhelp32Snapshot.argtypes = [ctypes.c_ulong, ctypes.c_ulong]
        kernel32.CreateToolhelp32Snapshot.restype = ctypes.c_void_p
        kernel32.Process32FirstW.argtypes = [ctypes.c_void_p, ctypes.POINTER(_PROCESSENTRY32W)]
        kernel32.Process32FirstW.restype = ctypes.c_int
        kernel32.Process32NextW.argtypes = [ctypes.c_void_p, ctypes.POINTER(_PROCESSENTRY32W)]
        kernel32.Process32NextW.restype = ctypes.c_int
        kernel32.OpenProcess.argtypes = [ctypes.c_ulong, ctypes.c_int, ctypes.c_ulong]
        kernel32.OpenProcess.restype = ctypes.c_void_p
        kernel32.TerminateProcess.argtypes = [ctypes.c_void_p, ctypes.c_uint]
        kernel32.TerminateProcess.restype = ctypes.c_int
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle.restype = ctypes.c_int

        snap = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
        if not snap or snap == INVALID_HANDLE_VALUE:
            return

        mt_pids = set()
        mtlib_pids = set()
        try:
            pe = _PROCESSENTRY32W()
            pe.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
            if kernel32.Process32FirstW(snap, ctypes.byref(pe)):
                while True:
                    exe = (pe.szExeFile or "").lower()
                    if exe == "mathtype.exe":
                        mt_pids.add(int(pe.th32ProcessID))
                    elif exe == "mathtypelib.exe":
                        mtlib_pids.add(int(pe.th32ProcessID))
                    if not kernel32.Process32NextW(snap, ctypes.byref(pe)):
                        break
        finally:
            kernel32.CloseHandle(snap)

        if not mt_pids and not mtlib_pids:
            return

        # Kiểm tra xem có cửa sổ MathType.exe nào đang hiển thị trên màn hình không
        has_visible_ui = False
        if mt_pids:
            WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_void_p, ctypes.c_void_p)
            user32.EnumWindows.argtypes = [WNDENUMPROC, ctypes.c_void_p]
            user32.EnumWindows.restype = ctypes.c_int
            user32.IsWindowVisible.argtypes = [ctypes.c_void_p]
            user32.IsWindowVisible.restype = ctypes.c_int
            user32.GetWindowTextLengthW.argtypes = [ctypes.c_void_p]
            user32.GetWindowTextLengthW.restype = ctypes.c_int
            user32.GetWindowThreadProcessId.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_ulong)]
            user32.GetWindowThreadProcessId.restype = ctypes.c_ulong

            def _enum_cb(hwnd, _lparam):
                nonlocal has_visible_ui
                if user32.IsWindowVisible(hwnd) and user32.GetWindowTextLengthW(hwnd) > 0:
                    pid = ctypes.c_ulong(0)
                    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                    if int(pid.value) in mt_pids:
                        has_visible_ui = True
                        return 0  # Stop enumeration
                return 1

            user32.EnumWindows(WNDENUMPROC(_enum_cb), 0)

        if has_visible_ui:
            return

        for pid in (mt_pids | mtlib_pids):
            h_proc = kernel32.OpenProcess(PROCESS_TERMINATE, 0, pid)
            if h_proc:
                try:
                    kernel32.TerminateProcess(h_proc, 1)
                finally:
                    kernel32.CloseHandle(h_proc)
    except Exception:
        pass


class MathTypeConverter:
    """
    Bộ chuyển đổi LaTeX -> MathType 7.0 OLE + WMF chạy trực tiếp trong RAM.
    Dùng với câu lệnh `with MathTypeConverter() as mt:` để tự động quản lý
    vòng đời COM STA, MT6.dll và cache công thức trùng lặp.
    """

    def __init__(self, dll_path: Optional[str] = None):
        self.dll_path = dll_path or find_mathtype_dll()
        if not self.dll_path:
            raise RuntimeError(
                "Không tìm thấy MathType (MT6.dll 64-bit) trên máy. "
                "Vui lòng cài đặt MathType 6.9/7.x trên Windows để sử dụng tính năng này."
            )
        self._cache: Dict[Tuple[str, bool], MathTypeEquation] = {}
        self._ole32 = None
        self._gdi32 = None
        self._kernel32 = None
        self._mt = None
        self._clsid = None
        self._pUnk = None
        self._pPS = None
        self._pDO = None
        self._pOle = None
        self._pInitStg = None
        self._pInitLB = None
        self._connected = False
        self._ole_inited = False
        self._lock_acquired = False

    def _make_guid(self, s: str) -> _GUID:
        g = _GUID()
        self._ole32.CLSIDFromString(ctypes.c_wchar_p(s), ctypes.byref(g))
        return g

    def open(self) -> "MathTypeConverter":
        _MT_LOCK.acquire()
        self._lock_acquired = True
        try:
            # Dọn sẵn tiến trình headless zombie (nếu có) để CoCreateInstance luôn phản hồi < 300ms
            _cleanup_headless_mathtype()

            self._ole32 = ctypes.windll.ole32
            self._gdi32 = ctypes.windll.gdi32
            self._kernel32 = ctypes.windll.kernel32

            # Configure ctypes prototypes
            self._ole32.CoCreateInstance.argtypes = [
                ctypes.POINTER(_GUID), ctypes.c_void_p, ctypes.c_ulong,
                ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p),
            ]
            self._ole32.CoCreateInstance.restype = ctypes.c_long
            self._ole32.CreateILockBytesOnHGlobal.argtypes = [
                ctypes.c_void_p, ctypes.c_int, ctypes.POINTER(ctypes.c_void_p),
            ]
            self._ole32.CreateILockBytesOnHGlobal.restype = ctypes.c_long
            self._ole32.StgCreateDocfileOnILockBytes.argtypes = [
                ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong, ctypes.POINTER(ctypes.c_void_p),
            ]
            self._ole32.StgCreateDocfileOnILockBytes.restype = ctypes.c_long
            self._ole32.GetHGlobalFromILockBytes.argtypes = [
                ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p),
            ]
            self._ole32.GetHGlobalFromILockBytes.restype = ctypes.c_long
            self._ole32.WriteClassStg.argtypes = [ctypes.c_void_p, ctypes.POINTER(_GUID)]
            self._ole32.WriteClassStg.restype = ctypes.c_long
            self._ole32.OleSave.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_int]
            self._ole32.OleSave.restype = ctypes.c_long
            self._ole32.ReleaseStgMedium.argtypes = [ctypes.POINTER(_STGMEDIUM)]
            self._ole32.ReleaseStgMedium.restype = None

            self._kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
            self._kernel32.GlobalLock.restype = ctypes.c_void_p
            self._kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
            self._kernel32.GlobalUnlock.restype = ctypes.c_int
            self._kernel32.GlobalSize.argtypes = [ctypes.c_void_p]
            self._kernel32.GlobalSize.restype = ctypes.c_size_t

            self._gdi32.GetMetaFileBitsEx.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_void_p]
            self._gdi32.GetMetaFileBitsEx.restype = ctypes.c_uint

            hr_ole = self._ole32.OleInitialize(None)
            # S_OK (0) or S_FALSE (1) both mean COM STA is active on this thread
            if hr_ole in (0, 1):
                self._ole_inited = True

            self._mt = ctypes.WinDLL(self.dll_path)
            self._mt.MTAPIConnect.argtypes = [ctypes.c_short, ctypes.c_short]
            self._mt.MTAPIConnect.restype = ctypes.c_long
            self._mt.MTAPIDisconnect.argtypes = []
            self._mt.MTAPIDisconnect.restype = ctypes.c_long
            self._mt.MTSetEqnFromLangStr.argtypes = [
                ctypes.c_void_p, ctypes.c_short, ctypes.c_wchar_p, ctypes.c_long,
            ]
            self._mt.MTSetEqnFromLangStr.restype = ctypes.c_long
            self._mt.MTGetLastDimension.argtypes = [ctypes.c_short]
            self._mt.MTGetLastDimension.restype = ctypes.c_long
            self._mt.MTCloseOleObject.argtypes = [ctypes.c_ulong, ctypes.c_void_p]
            self._mt.MTCloseOleObject.restype = ctypes.c_long

            rc = self._mt.MTAPIConnect(0, 15)
            if rc != 0:
                raise RuntimeError(f"MTAPIConnect thất bại (rc={rc})")
            self._connected = True

            iid_unk = self._make_guid(IID_IUNKNOWN_STR)
            iid_ps = self._make_guid(IID_IPERSISTSTORAGE_STR)
            iid_do = self._make_guid(IID_IDATAOBJECT_STR)

            # Try MathType 7 CLSID first, fallback to MathType 6 CLSID
            pUnk = ctypes.c_void_p()
            clsid = self._make_guid(CLSID_MATHTYPE7_STR)
            hr = self._ole32.CoCreateInstance(
                ctypes.byref(clsid), None, 4, ctypes.byref(iid_unk), ctypes.byref(pUnk)
            )
            if hr != 0 or not pUnk.value:
                clsid = self._make_guid(CLSID_MATHTYPE6_STR)
                hr = self._ole32.CoCreateInstance(
                    ctypes.byref(clsid), None, 4, ctypes.byref(iid_unk), ctypes.byref(pUnk)
                )
            if hr != 0 or not pUnk.value:
                raise RuntimeError(
                    f"Không thể khởi tạo COM Equation.DSMT4 (hr=0x{hr & 0xFFFFFFFF:08X}). "
                    "Hãy kiểm tra xem MathType.exe có bị treo tiến trình nền không."
                )

            self._clsid = clsid
            self._pUnk = pUnk
            self._iid_unk = iid_unk
            self._iid_ps = iid_ps
            self._iid_do = iid_do
            self._iid_ole = self._make_guid(IID_IOLEOBJECT_STR)

            # Anchor object keeps MathType.exe LocalServer32 alive across all convert() calls
            pOle = ctypes.c_void_p()
            hr_ole_qi = _com_call(
                pUnk, 0, ctypes.c_long,
                [ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p)],
                ctypes.byref(self._iid_ole), ctypes.byref(pOle),
            )
            if hr_ole_qi == 0 and pOle.value:
                self._pOle = pOle

            return self
        except Exception:
            self.close()
            raise

    def close(self):
        try:
            if self._pOle and self._pOle.value:
                try:
                    # IOleObject::Close(OLECLOSE_NOSAVE = 1) — vtable index 6
                    _com_call(self._pOle, 6, ctypes.c_long, [ctypes.c_ulong], 1)
                except Exception:
                    pass
            for attr in ("_pOle", "_pDO", "_pPS", "_pInitStg", "_pInitLB", "_pUnk"):
                ptr = getattr(self, attr, None)
                if ptr and ptr.value:
                    try:
                        _com_call(ptr, 2, ctypes.c_ulong, [])  # Release
                    except Exception:
                        pass
                    setattr(self, attr, None)
            if self._mt and self._connected:
                try:
                    self._mt.MTAPIDisconnect()
                except Exception:
                    pass
                self._connected = False
            if self._ole32 and self._ole_inited:
                try:
                    self._ole32.OleUninitialize()
                except Exception:
                    pass
                self._ole_inited = False
            _cleanup_headless_mathtype()
        finally:
            if self._lock_acquired:
                self._lock_acquired = False
                _MT_LOCK.release()

    def __enter__(self) -> "MathTypeConverter":
        return self.open()

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()
        return False

    def convert(self, latex: str, is_display: bool = False) -> Optional[MathTypeEquation]:
        """
        Biên dịch 1 công thức LaTeX -> MathTypeEquation (ole_bytes, wmf_bytes, width_pt, height_pt, baseline_pt).
        Tạo 1 instance Equation.DSMT4 sạch trên cùng server MathType.exe (~25-40ms/công thức)
        để đảm bảo công thức hoàn toàn độc lập, không bị cộng dồn. Có cache tự động cho công thức trùng lặp.
        """
        tex_wrapped = _prepare_latex_for_mathtype(latex, is_display=is_display)
        cache_key = (tex_wrapped, is_display)
        if cache_key in self._cache:
            return self._cache[cache_key]

        pU = ctypes.c_void_p()
        pPS = ctypes.c_void_p()
        pDO = ctypes.c_void_p()
        pOle = ctypes.c_void_p()
        pInitLB = ctypes.c_void_p()
        pInitStg = ctypes.c_void_p()
        try:
            hr = self._ole32.CoCreateInstance(
                ctypes.byref(self._clsid), None, 4, ctypes.byref(self._iid_unk), ctypes.byref(pU)
            )
            if hr != 0 or not pU.value:
                return None

            _com_call(
                pU, 0, ctypes.c_long,
                [ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p)],
                ctypes.byref(self._iid_ps), ctypes.byref(pPS),
            )
            _com_call(
                pU, 0, ctypes.c_long,
                [ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p)],
                ctypes.byref(self._iid_do), ctypes.byref(pDO),
            )
            _com_call(
                pU, 0, ctypes.c_long,
                [ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p)],
                ctypes.byref(self._iid_ole), ctypes.byref(pOle),
            )

            # InitNew trên in-memory storage
            self._ole32.CreateILockBytesOnHGlobal(None, 1, ctypes.byref(pInitLB))
            self._ole32.StgCreateDocfileOnILockBytes(
                pInitLB, STGM_CREATE | STGM_READWRITE | STGM_SHARE_EXCLUSIVE, 0, ctypes.byref(pInitStg)
            )
            self._ole32.WriteClassStg(pInitStg, ctypes.byref(self._clsid))
            _com_call(pPS, 5, ctypes.c_long, [ctypes.c_void_p], pInitStg)

            rc = self._mt.MTSetEqnFromLangStr(
                pU, MTLANG_TEX_INPUT, tex_wrapped, len(tex_wrapped)
            )
            # Fallback: nếu display \[...\] lỗi, thử lại dạng inline $...$
            if rc != 0 and is_display:
                alt = _prepare_latex_for_mathtype(latex, is_display=False)
                rc = self._mt.MTSetEqnFromLangStr(pU, MTLANG_TEX_INPUT, alt, len(alt))
            if rc != 0:
                return None

            w_pt = self._mt.MTGetLastDimension(MTDIM_WIDTH) / 32.0
            h_pt = self._mt.MTGetLastDimension(MTDIM_HEIGHT) / 32.0
            b_pt = self._mt.MTGetLastDimension(MTDIM_BASELINE) / 32.0
            if w_pt <= 0 or h_pt <= 0:
                w_pt = max(w_pt, 8.0)
                h_pt = max(h_pt, 12.0)

            # 1. Save OLE Compound File entirely in memory
            pLB = ctypes.c_void_p()
            self._ole32.CreateILockBytesOnHGlobal(None, 1, ctypes.byref(pLB))
            pStg = ctypes.c_void_p()
            self._ole32.StgCreateDocfileOnILockBytes(
                pLB, STGM_CREATE | STGM_READWRITE | STGM_SHARE_EXCLUSIVE, 0, ctypes.byref(pStg)
            )
            try:
                self._ole32.WriteClassStg(pStg, ctypes.byref(self._clsid))
                hr_save = self._ole32.OleSave(pPS, pStg, 0)
                _com_call(pPS, 8, ctypes.c_long, [ctypes.c_void_p], None)  # SaveCompleted(NULL)
                _com_call(pStg, 9, ctypes.c_long, [ctypes.c_ulong], 0)  # Commit
            finally:
                _com_call(pStg, 2, ctypes.c_ulong, [])  # Release pStg

            if hr_save != 0:
                _com_call(pLB, 2, ctypes.c_ulong, [])
                return None

            hGlob = ctypes.c_void_p()
            self._ole32.GetHGlobalFromILockBytes(pLB, ctypes.byref(hGlob))
            sz_ole = self._kernel32.GlobalSize(hGlob)
            ptr_ole = self._kernel32.GlobalLock(hGlob)
            ole_bytes = ctypes.string_at(ptr_ole, sz_ole)
            self._kernel32.GlobalUnlock(hGlob)
            _com_call(pLB, 2, ctypes.c_ulong, [])

            # 2. Extract WMF vector preview
            fe = _FORMATETC(3, None, 1, -1, 32)  # CF_METAFILEPICT=3, DVASPECT_CONTENT=1, TYMED_MFPICT=32
            med = _STGMEDIUM()
            hr_gd = _com_call(
                pDO, 3, ctypes.c_long,
                [ctypes.POINTER(_FORMATETC), ctypes.POINTER(_STGMEDIUM)],
                ctypes.byref(fe), ctypes.byref(med),
            )
            if hr_gd != 0:
                return None

            try:
                ptr_mfp = self._kernel32.GlobalLock(med.hGlobal)
                mfp = ctypes.cast(ptr_mfp, ctypes.POINTER(_METAFILEPICT)).contents
                hmf = mfp.hMF
                sz_wmf = self._gdi32.GetMetaFileBitsEx(hmf, 0, None)
                raw_buf = ctypes.create_string_buffer(sz_wmf)
                self._gdi32.GetMetaFileBitsEx(hmf, sz_wmf, raw_buf)
                self._kernel32.GlobalUnlock(med.hGlobal)
            finally:
                self._ole32.ReleaseStgMedium(ctypes.byref(med))

            wmf_bytes = _make_placeable_wmf(raw_buf.raw, w_pt, h_pt)
            eqn = MathTypeEquation(
                ole_bytes=ole_bytes,
                wmf_bytes=wmf_bytes,
                width_pt=w_pt,
                height_pt=h_pt,
                baseline_pt=b_pt,
            )
            self._cache[cache_key] = eqn
            return eqn
        finally:
            if pOle.value:
                try:
                    _com_call(pOle, 6, ctypes.c_long, [ctypes.c_ulong], 1)  # IOleObject::Close(NOSAVE)
                except Exception:
                    pass
            for ptr in (pOle, pDO, pPS, pInitStg, pInitLB, pU):
                if ptr.value:
                    try:
                        _com_call(ptr, 2, ctypes.c_ulong, [])  # Release
                    except Exception:
                        pass


# ---------------------------------------------------------------------------
# OOXML Embedder for python-docx
# ---------------------------------------------------------------------------
class DocxMathTypeEmbedder:
    """
    Nhúng MathTypeEquation vào python-docx Document / Paragraph:
    - Tự động đánh số oleObject{N}.bin & image_mt_{N}.wmf không bao giờ trùng với part có sẵn.
    - Tái sử dụng cùng 1 part nếu 2 vị trí có cùng công thức (tối ưu dung lượng file .docx).
    - Căn chỉnh baseline chính xác bằng <w:position w:val="-{baseline_half_pt}"/>.
    """

    def __init__(self, doc):
        self.doc = doc
        self.doc_part = doc.part
        self.package = doc.part.package
        self._next_ole_idx = self._find_next_index("/word/embeddings/oleObject", ".bin")
        self._next_wmf_idx = self._find_next_index("/word/media/image_mt_", ".wmf")
        self._shape_counter = 1025
        self._obj_counter = 1800000001
        self._shapetype_emitted = False
        # Deduplicate embedded parts for identical equations in the same document
        self._part_cache: Dict[int, Tuple[str, str]] = {}

    def _find_next_index(self, prefix: str, suffix: str) -> int:
        max_idx = 0
        for part in self.package.iter_parts():
            uri = str(part.partname)
            if uri.startswith(prefix) and uri.endswith(suffix):
                mid = uri[len(prefix) : -len(suffix)]
                if mid.isdigit():
                    max_idx = max(max_idx, int(mid))
        return max_idx + 1

    def _add_parts(self, eqn: MathTypeEquation) -> Tuple[str, str]:
        eq_id = id(eqn)
        if eq_id in self._part_cache:
            return self._part_cache[eq_id]

        # 1. Add OLE binary part
        ole_uri = PackURI(f"/word/embeddings/oleObject{self._next_ole_idx}.bin")
        self._next_ole_idx += 1
        ole_part = Part(ole_uri, CT_OLE_OBJECT, eqn.ole_bytes, self.package)
        rId_ole = self.doc_part.relate_to(ole_part, RT_OLE_OBJECT)

        # 2. Add WMF preview image part
        wmf_uri = PackURI(f"/word/media/image_mt_{self._next_wmf_idx}.wmf")
        self._next_wmf_idx += 1
        wmf_part = Part(wmf_uri, CT_WMF, eqn.wmf_bytes, self.package)
        rId_wmf = self.doc_part.relate_to(wmf_part, RT.IMAGE)

        self._part_cache[eq_id] = (rId_ole, rId_wmf)
        return rId_ole, rId_wmf

    def add_equation_to_paragraph(
        self,
        paragraph,
        eqn: MathTypeEquation,
        is_display: bool = False,
    ):
        """Chèn 1 MathType OLE Object (kèm WMF preview & baseline) vào cuối `paragraph`."""
        rId_ole, rId_wmf = self._add_parts(eqn)

        shape_id = f"_x0000_i{self._shape_counter}"
        self._shape_counter += 1
        obj_id = f"_{self._obj_counter}"
        self._obj_counter += 1

        dxa_orig = max(1, int(round(eqn.width_pt * 20.0)))
        dya_orig = max(1, int(round(eqn.height_pt * 20.0)))
        # MathType baseline in Word: negative half-points shifts the equation down so its baseline matches text
        pos_half_pt = -int(round(eqn.baseline_pt * 2.0)) if not is_display else 0

        shapetype_xml = ""
        if not self._shapetype_emitted:
            self._shapetype_emitted = True
            shapetype_xml = (
                '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
                'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
                '<v:stroke joinstyle="miter"/>'
                '<v:formulas>'
                '<v:f eqn="if lineDrawn pixelLineWidth 0"/>'
                '<v:f eqn="sum @0 1 0"/>'
                '<v:f eqn="sum 0 0 @1"/>'
                '<v:f eqn="prod @2 1 2"/>'
                '<v:f eqn="prod @3 21600 pixelWidth"/>'
                '<v:f eqn="prod @3 21600 pixelHeight"/>'
                '<v:f eqn="sum @0 0 1"/>'
                '<v:f eqn="prod @6 1 2"/>'
                '<v:f eqn="prod @7 21600 pixelWidth"/>'
                '<v:f eqn="sum @8 21600 0"/>'
                '<v:f eqn="prod @7 21600 pixelHeight"/>'
                '<v:f eqn="sum @10 21600 0"/>'
                '</v:formulas>'
                '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
                '<o:lock v:ext="edit" aspectratio="t"/>'
                '</v:shapetype>'
            )

        rpr_xml = f'<w:rPr><w:position w:val="{pos_half_pt}"/></w:rPr>' if pos_half_pt != 0 else ""

        run_xml = (
            '<w:r '
            'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:v="urn:schemas-microsoft-com:vml" '
            'xmlns:o="urn:schemas-microsoft-com:office:office">'
            f'{rpr_xml}'
            f'<w:object w:dxaOrig="{dxa_orig}" w:dyaOrig="{dya_orig}">'
            f'{shapetype_xml}'
            f'<v:shape id="{shape_id}" type="#_x0000_t75" '
            f'style="width:{eqn.width_pt:.2f}pt;height:{eqn.height_pt:.2f}pt" o:ole="">'
            f'<v:imagedata r:id="{rId_wmf}" o:title=""/>'
            '</v:shape>'
            f'<o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="{shape_id}" '
            f'DrawAspect="Content" ObjectID="{obj_id}" r:id="{rId_ole}"/>'
            '</w:object>'
            '</w:r>'
        )

        r_elem = parse_xml(run_xml)
        paragraph._p.append(r_elem)
        return r_elem


# ---------------------------------------------------------------------------
# In-Place .docx Converter: Word Equation (OMML) + LaTeX ($..$, $$..$$) -> MathType OLE
# ---------------------------------------------------------------------------
_MATH_TOKEN_RE = re.compile(r'(\$\$[\s\S]+?\$\$|(?<!\\)\$(?!\$)(?:[^\$\\]|\\.)+?(?<!\\)\$)')
_OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_TAG_OMATH = f"{{{_OMML_NS}}}oMath"
_TAG_OMATH_PARA = f"{{{_OMML_NS}}}oMathPara"


def _iter_all_docx_paragraphs(doc):
    """Duyệt mọi paragraph trong body và trong mọi bảng (kể cả bảng lồng nhau)."""
    for p in doc.paragraphs:
        yield p

    def _walk_table(tbl):
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
                for sub_tbl in cell.tables:
                    yield from _walk_table(sub_tbl)

    for tbl in doc.tables:
        yield from _walk_table(tbl)


def _is_plain_text_run(r_elem) -> bool:
    forbidden = {
        qn("w:drawing"),
        qn("w:pict"),
        qn("w:object"),
        qn("w:fldChar"),
        qn("w:instrText"),
    }
    for child in r_elem:
        if child.tag in forbidden:
            return False
    return True


def _get_run_text(r_elem) -> str:
    return "".join(child.text for child in r_elem if child.tag == qn("w:t") and child.text)


def _clone_text_run(template_r, text: str):
    import copy as _copy
    new_r = OxmlElement("w:r")
    rPr = template_r.find(qn("w:rPr"))
    if rPr is not None:
        new_r.append(_copy.deepcopy(rPr))
    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    new_r.append(t)
    return new_r


def count_docx_equations(
    doc,
    convert_omml: bool = True,
    convert_latex: bool = True,
) -> int:
    """Đếm nhanh tổng số công thức OMML và LaTeX ($..$, $$..$$) trong file .docx (<20ms)."""
    total = 0
    for p in _iter_all_docx_paragraphs(doc):
        p_elem = p._p
        if convert_omml:
            for child in p_elem:
                if child.tag in (_TAG_OMATH, _TAG_OMATH_PARA):
                    total += 1
        if convert_latex:
            buf = []
            for child in p_elem:
                if child.tag == qn("w:r") and _is_plain_text_run(child):
                    txt = _get_run_text(child)
                    if txt:
                        buf.append(txt)
                else:
                    if buf:
                        seg = "".join(buf)
                        if "$" in seg:
                            total += len(_MATH_TOKEN_RE.findall(seg))
                        buf.clear()
            if buf:
                seg = "".join(buf)
                if "$" in seg:
                    total += len(_MATH_TOKEN_RE.findall(seg))
    return total


def _convert_omml_children_in_paragraph(
    paragraph,
    mt: MathTypeConverter,
    embedder: DocxMathTypeEmbedder,
    on_step: Optional[Callable[[], None]] = None,
    cancel_event: Optional[threading.Event] = None,
) -> Tuple[int, int]:
    """Chuyển tất cả <m:oMathPara> và <m:oMath> trực tiếp trong paragraph sang MathType OLE."""
    from core.omml_converter import omml_element_to_latex, clean_math_latex

    p_elem = paragraph._p
    ok_count = 0
    fail_count = 0

    for child in list(p_elem):
        if child.tag not in (_TAG_OMATH, _TAG_OMATH_PARA):
            continue
        if cancel_event is not None and cancel_event.is_set():
            raise InterruptedError("Đã hủy chuyển đổi theo yêu cầu người dùng.")

        is_display = (child.tag == _TAG_OMATH_PARA)
        if is_display:
            inner_omaths = [c for c in child if c.tag == _TAG_OMATH]
            latex_parts = [clean_math_latex(omml_element_to_latex(om)).strip() for om in inner_omaths]
            latex_str = " ".join(lp for lp in latex_parts if lp)
        else:
            latex_str = clean_math_latex(omml_element_to_latex(child)).strip()

        if not latex_str:
            if on_step is not None:
                on_step()
            continue

        eqn = mt.convert(latex_str, is_display=is_display)
        if eqn is not None:
            ole_run = embedder.add_equation_to_paragraph(paragraph, eqn, is_display=is_display)
            p_elem.remove(ole_run)
            pos = list(p_elem).index(child)
            p_elem.insert(pos, ole_run)
            p_elem.remove(child)
            ok_count += 1
        else:
            # Giữ nguyên OMML gốc nếu không dịch được để tuyệt đối không mất công thức
            fail_count += 1

        if on_step is not None:
            on_step()

    return ok_count, fail_count


def _convert_latex_runs_in_paragraph(
    paragraph,
    mt: MathTypeConverter,
    embedder: DocxMathTypeEmbedder,
    on_step: Optional[Callable[[], None]] = None,
    cancel_event: Optional[threading.Event] = None,
) -> Tuple[int, int]:
    """Chuyển tất cả $...$ và $$...$$ trong paragraph sang MathType OLE (bảo toàn 100% ảnh & định dạng)."""
    p_elem = paragraph._p
    groups = []
    cur = []
    for child in list(p_elem):
        if child.tag == qn("w:r") and _is_plain_text_run(child):
            cur.append(child)
        else:
            if cur:
                groups.append(cur)
                cur = []
    if cur:
        groups.append(cur)

    ok_count = 0
    fail_count = 0

    for run_group in groups:
        full_text = ""
        char_owners = []
        for r_el in run_group:
            txt = _get_run_text(r_el)
            if txt:
                full_text += txt
                char_owners.extend([r_el] * len(txt))

        if "$" not in full_text:
            continue
        matches = list(_MATH_TOKEN_RE.finditer(full_text))
        if not matches:
            continue

        insert_anchor = run_group[0]
        new_elements = []

        def _emit_slice(s_i: int, e_i: int):
            if s_i >= e_i:
                return
            owner = char_owners[s_i]
            start = s_i
            for idx in range(s_i + 1, e_i):
                if char_owners[idx] is not owner:
                    new_elements.append(_clone_text_run(owner, full_text[start:idx]))
                    owner = char_owners[idx]
                    start = idx
            new_elements.append(_clone_text_run(owner, full_text[start:e_i]))

        cursor = 0
        for m in matches:
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Đã hủy chuyển đổi theo yêu cầu người dùng.")

            s_i, e_i = m.start(), m.end()
            _emit_slice(cursor, s_i)

            raw_tok = m.group(0)
            is_display = raw_tok.startswith("$$") and raw_tok.endswith("$$")
            inner = raw_tok[2:-2].strip() if is_display else raw_tok[1:-1].strip()

            eqn = mt.convert(inner, is_display=is_display) if inner else None
            if eqn is not None:
                ole_run = embedder.add_equation_to_paragraph(paragraph, eqn, is_display=is_display)
                p_elem.remove(ole_run)
                new_elements.append(ole_run)
                ok_count += 1
            else:
                _emit_slice(s_i, e_i)
                fail_count += 1
            cursor = e_i

            if on_step is not None:
                on_step()

        _emit_slice(cursor, len(full_text))

        anchor_pos = list(p_elem).index(insert_anchor)
        for offset, el in enumerate(new_elements):
            p_elem.insert(anchor_pos + offset, el)
        for old_r in run_group:
            p_elem.remove(old_r)

    return ok_count, fail_count


_QUESTION_RESET_RE = re.compile(r"^\s*(?:Câu|Bài|PHẦN|Phần)\s+(?:\d+|[IVXLCDM]+)\b", re.IGNORECASE)
_CHOICE_START_RE = re.compile(r"^\s*([A-D])\.\s*")
_CHOICE_INLINE_RE = re.compile(r"(?:^|(?<=[\s\.\;\,\)\]\}]))([A-D])\.(?=\s|$)")
_GEOM_PREFIX_RE = re.compile(
    r"(?:điểm|đỉnh|đoạn|tam\s+giác|tứ\s+diện|mặt\s+phẳng|đường\s+thẳng|hình|tại|,)\s*$",
    re.IGNORECASE,
)


def _set_run_bold(r_elem, bold: bool = True):
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_elem.insert(0, rPr)
    b = rPr.find(qn("w:b"))
    if bold:
        if b is None:
            b = OxmlElement("w:b")
            rPr.append(b)
        b.attrib.pop(qn("w:val"), None)
    else:
        if b is not None:
            rPr.remove(b)


def _ensure_leading_choice_label_bold(p_elem) -> Optional[str]:
    """
    Nếu paragraph bắt đầu bằng 'A.', 'B.', 'C.', 'D.', tách nhãn đó ra run riêng và in đậm (bold=True).
    Trả về chữ cái ('A'..'D') nếu khớp, ngược lại None.
    """
    import copy as _copy

    for child in list(p_elem):
        if child.tag == qn("w:pPr"):
            continue
        if child.tag != qn("w:r") or not _is_plain_text_run(child):
            return None
        txt = _get_run_text(child)
        if not txt or not txt.strip():
            continue
        m = _CHOICE_START_RE.match(txt)
        if not m:
            return None
        letter = m.group(1)
        label_end = m.end()
        label_text = f"{letter}. "
        rest_text = txt[label_end:]

        lbl_r = _clone_text_run(child, label_text)
        _set_run_bold(lbl_r, True)

        idx = list(p_elem).index(child)
        p_elem.insert(idx, lbl_r)
        if rest_text:
            rest_r = _clone_text_run(child, rest_text)
            p_elem.insert(idx + 1, rest_r)
        p_elem.remove(child)
        return letter
    return None


def _split_merged_choices_in_paragraph(p_elem, seen_a: bool) -> list:
    """
    Context-Aware State Machine (tuân thủ AGENTS.md #2):
    Nếu 1 paragraph chứa nhiều phương án trắc nghiệm dính cùng dòng (VD: 'B. (0;2). C. (2;+∞). D. (-2;0).'),
    tách chúng thành các paragraph riêng biệt, bảo toàn 100% MathType OLE / ảnh / định dạng.
    Chỉ tách B./C./D. khi đã thấy nhãn đứng trước theo đúng thứ tự A -> B -> C -> D.
    """
    import copy as _copy

    children = list(p_elem)
    pPr = p_elem.find(qn("w:pPr"))
    content_children = [c for c in children if c.tag != qn("w:pPr")]
    if not content_children:
        return [p_elem]

    # Xác định trạng thái nhãn đầu đoạn
    first_text = ""
    for c in content_children:
        if c.tag == qn("w:r") and _is_plain_text_run(c):
            t = _get_run_text(c)
            if t.strip():
                first_text = t
                break
        else:
            break

    m_start = _CHOICE_START_RE.match(first_text)
    if m_start:
        start_letter = m_start.group(1)
        if start_letter != "A" and not seen_a:
            return [p_elem]
        last_letter = start_letter
    elif seen_a:
        last_letter = "A"
    else:
        return [p_elem]

    order = {"A": 0, "B": 1, "C": 2, "D": 3}

    # Duyệt các child để tìm điểm cắt hợp lệ cho nhãn kế tiếp (B., C., D.)
    segments: list[list] = [[]]
    first_non_empty_seen = False

    for child in content_children:
        if child.tag != qn("w:r") or not _is_plain_text_run(child):
            segments[-1].append(child)
            first_non_empty_seen = True
            continue

        txt = _get_run_text(child)
        if not txt:
            segments[-1].append(child)
            continue

        cursor = 0
        made_split = False
        for m in _CHOICE_INLINE_RE.finditer(txt):
            letter = m.group(1)
            # Bỏ qua nhãn ở ngay đầu đoạn văn bản
            if not first_non_empty_seen and m.start() == 0 and not txt[:m.start()].strip():
                continue
            # Chỉ chấp nhận nhãn tăng dần hợp lệ (A->B->C->D)
            if order[letter] <= order[last_letter]:
                continue
            # Không cắt nếu trước đó là ngữ cảnh hình học ('điểm A, B.')
            prefix_ctx = txt[max(0, m.start() - 25):m.start()]
            if _GEOM_PREFIX_RE.search(prefix_ctx):
                continue

            before = txt[cursor:m.start()].rstrip()
            if before:
                segments[-1].append(_clone_text_run(child, before))

            # Bắt đầu đoạn phương án mới
            segments.append([])
            cursor = m.start()
            last_letter = letter
            made_split = True

        if made_split:
            tail = txt[cursor:].lstrip()
            if tail:
                segments[-1].append(_clone_text_run(child, tail))
        else:
            segments[-1].append(child)

        if txt.strip():
            first_non_empty_seen = True

    if len(segments) <= 1:
        return [p_elem]

    # Tạo lại các paragraph mới thay thế ngay sau p_elem
    parent = p_elem.getparent()
    if parent is None:
        return [p_elem]

    # Làm sạch p_elem và nạp segment đầu tiên
    for c in content_children:
        p_elem.remove(c)
    for el in segments[0]:
        p_elem.append(el)

    created = [p_elem]
    insert_pos = list(parent).index(p_elem) + 1
    for seg in segments[1:]:
        new_p = OxmlElement("w:p")
        if pPr is not None:
            new_p.append(_copy.deepcopy(pPr))
        for el in seg:
            new_p.append(el)
        parent.insert(insert_pos, new_p)
        insert_pos += 1
        created.append(new_p)

    return created


def normalize_choices_in_docx(doc):
    """
    Chuẩn hóa hiển thị phương án trắc nghiệm A., B., C., D. trong file Word:
    1. Tách các phương án bị dính cùng dòng (B. ... C. ... D. ...) sang dòng riêng (có ngữ cảnh).
    2. Đảm bảo nhãn A., B., C., D. ở đầu mỗi dòng phương án luôn được in đậm (bold=True).
    Bảo toàn 100% MathType OLE, hình ảnh và văn bản hình học.
    """
    seen_a = False
    for p_elem in list(doc.element.body):
        if p_elem.tag != qn("w:p"):
            continue
        plain_txt = "".join(
            _get_run_text(c) for c in p_elem if c.tag == qn("w:r") and _is_plain_text_run(c)
        )
        if _QUESTION_RESET_RE.match(plain_txt):
            seen_a = False
            continue

        result_ps = _split_merged_choices_in_paragraph(p_elem, seen_a=seen_a)
        for rp in result_ps:
            rp_txt = "".join(
                _get_run_text(c) for c in rp if c.tag == qn("w:r") and _is_plain_text_run(c)
            )
            m_st = _CHOICE_START_RE.match(rp_txt)
            if m_st:
                lbl = m_st.group(1)
                if lbl == "A":
                    seen_a = True
                    _ensure_leading_choice_label_bold(rp)
                elif seen_a:
                    _ensure_leading_choice_label_bold(rp)


def convert_docx_to_mathtype(
    src_path: str,
    dst_path: str,
    mt: MathTypeConverter,
    convert_omml: bool = True,
    convert_latex: bool = True,
    on_progress: Optional[Callable[[int, int], None]] = None,
    cancel_event: Optional[threading.Event] = None,
    format_choices: bool = True,
    standardize: bool = True,
    margin_preset: str = "compact",
    choice_layout: str = "auto",
    renumber_questions: bool = False,
) -> Dict[str, int]:
    """
    Chuyển đổi trực tiếp công thức trong file .docx có sẵn sang MathType 7.0 OLE:
    - convert_omml=True: đổi Word Equation (<m:oMath>, <m:oMathPara>) -> MathType OLE.
    - convert_latex=True: đổi LaTeX text ($...$, $$...$$) -> MathType OLE.
    - standardize=True: chạy bộ chuẩn hóa đẹp đề thi (A4, TNR 12pt, xếp đáp án thông minh 4/2/1, căn ảnh/bảng).
    - margin_preset: "compact" (1.5-1.5-2.0-1.5cm), "nd30" (2-2-3-2cm), "keep".
    - choice_layout: "auto" (ngắn 1 hàng / vừa 2x2 / dài 4 dòng), "4col", "2x2", "4row", "keep".
    - renumber_questions: True -> đánh lại thứ tự Câu 1:, Câu 2:... tuần tự.
    - on_progress(done, total): callback báo tiến độ theo từng công thức.
    - cancel_event: threading.Event để hủy ngang an toàn.
    Bảo toàn 100% ảnh, bảng biểu, lề, font, màu chữ và định dạng gốc.
    """
    from docx import Document

    doc = Document(str(src_path))
    embedder = DocxMathTypeEmbedder(doc)
    stats = {"omml_ok": 0, "latex_ok": 0, "fail": 0}

    total_eq = count_docx_equations(doc, convert_omml=convert_omml, convert_latex=convert_latex)
    done_eq = 0

    def _step():
        nonlocal done_eq
        done_eq += 1
        if on_progress is not None:
            on_progress(done_eq, total_eq)

    if on_progress is not None:
        on_progress(0, total_eq)

    for p in _iter_all_docx_paragraphs(doc):
        if cancel_event is not None and cancel_event.is_set():
            raise InterruptedError("Đã hủy chuyển đổi theo yêu cầu người dùng.")
        if convert_omml:
            o_ok, o_fail = _convert_omml_children_in_paragraph(
                p, mt, embedder, on_step=_step, cancel_event=cancel_event
            )
            stats["omml_ok"] += o_ok
            stats["fail"] += o_fail
        if convert_latex:
            l_ok, l_fail = _convert_latex_runs_in_paragraph(
                p, mt, embedder, on_step=_step, cancel_event=cancel_event
            )
            stats["latex_ok"] += l_ok
            stats["fail"] += l_fail

    if standardize:
        from core.docx_standardizer import standardize_docx
        std_stats = standardize_docx(
            doc,
            margin_preset=margin_preset,
            choice_layout=choice_layout,
            renumber_questions=renumber_questions,
        )
        stats["choice_groups"] = std_stats.get("choice_groups", 0)
    elif format_choices:
        normalize_choices_in_docx(doc)

    os.makedirs(os.path.dirname(os.path.abspath(dst_path)), exist_ok=True)
    doc.save(str(dst_path))
    return stats
