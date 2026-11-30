"""
알림 팝업 창 — 화면 오른쪽 아래에 '맨 위'로 뜨지만 포커스는 가져가지 않는다.

- Windows 기본 기능(ctypes + user32/gdi32)만 쓴다. 새 패키지·tkinter 없음.
- 창 속성: WS_EX_TOPMOST(다른 창 위) + WS_EX_NOACTIVATE(클릭해도 활성화 안 됨)
  + WS_EX_TOOLWINDOW(작업 표시줄·Alt+Tab에 안 나옴), 표시는 SW_SHOWNOACTIVATE.
  → 사용자가 입력 중인 창의 포커스를 빼앗지 않는다.
- 클릭하면 닫힌다. 클릭하지 않으면 CALSYNC_POPUP_SECONDS(기본 110분) 뒤 스스로 닫힌다.
- 새 팝업을 띄우기 전에 이전 팝업(같은 창 클래스)을 닫는다 — 반복 알림이 쌓이지 않게.
- 문구는 환경 변수(CALSYNC_NOTIFY_TITLE / BODY / HINT)로 받는다(명령줄에 넣지 않음).

notify.py가 별도 프로세스로 실행한다:  pythonw notify_popup.py
점검용(창을 보이지 않게 만들었다가 바로 닫음):  python notify_popup.py --selftest
"""

from __future__ import annotations

import ctypes
import os
import sys
from ctypes import wintypes

CLASS_NAME = "CalendarSyncNotifyPopup"
WIDTH, HEIGHT, MARGIN = 460, 180, 16
DEFAULT_SECONDS = 110 * 60  # 다음 반복 알림(2시간) 전에 닫힌다

# Win32 상수
WS_POPUP = 0x80000000
WS_BORDER = 0x00800000
WS_EX_TOPMOST = 0x00000008
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_NOACTIVATE = 0x08000000
SW_SHOWNOACTIVATE = 4
SWP_NOSIZE, SWP_NOMOVE, SWP_NOACTIVATE = 0x0001, 0x0002, 0x0010
HWND_TOPMOST = -1
WM_DESTROY, WM_CLOSE, WM_PAINT = 0x0002, 0x0010, 0x000F
WM_MOUSEACTIVATE, MA_NOACTIVATE = 0x0021, 3
WM_TIMER, WM_LBUTTONUP = 0x0113, 0x0202
SPI_GETWORKAREA = 0x0030
DT_WORDBREAK, DT_NOPREFIX, DT_SINGLELINE = 0x0010, 0x0800, 0x0020
TRANSPARENT = 1
IDC_HAND = 32649
TIMER_ID = 1

LRESULT = ctypes.c_ssize_t
WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)


class WNDCLASSW(ctypes.Structure):
    _fields_ = [
        ("style", wintypes.UINT), ("lpfnWndProc", WNDPROC),
        ("cbClsExtra", ctypes.c_int), ("cbWndExtra", ctypes.c_int),
        ("hInstance", wintypes.HINSTANCE), ("hIcon", wintypes.HICON),
        ("hCursor", wintypes.HANDLE), ("hbrBackground", wintypes.HBRUSH),
        ("lpszMenuName", wintypes.LPCWSTR), ("lpszClassName", wintypes.LPCWSTR),
    ]


class PAINTSTRUCT(ctypes.Structure):
    _fields_ = [
        ("hdc", wintypes.HDC), ("fErase", wintypes.BOOL), ("rcPaint", wintypes.RECT),
        ("fRestore", wintypes.BOOL), ("fIncUpdate", wintypes.BOOL),
        ("rgbReserved", ctypes.c_byte * 32),
    ]


def popup_position(work: tuple[int, int, int, int]) -> tuple[int, int]:
    """작업 영역(left, top, right, bottom) 오른쪽 아래 모서리 위치."""
    left, top, right, bottom = work
    return max(left, right - WIDTH - MARGIN), max(top, bottom - HEIGHT - MARGIN)


def _api():
    """64비트에서 핸들이 잘리지 않게 인자·반환 형식을 지정한 user32/gdi32."""
    u = ctypes.WinDLL("user32", use_last_error=True)
    g = ctypes.WinDLL("gdi32", use_last_error=True)
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    H, U, W, L = wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
    u.DefWindowProcW.argtypes = [H, U, W, L]
    u.DefWindowProcW.restype = LRESULT
    u.RegisterClassW.argtypes = [ctypes.POINTER(WNDCLASSW)]
    u.RegisterClassW.restype = wintypes.ATOM
    u.CreateWindowExW.argtypes = [wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
                                  ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                  H, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID]
    u.CreateWindowExW.restype = H
    u.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
    u.FindWindowW.restype = H
    u.PostMessageW.argtypes = [H, U, W, L]
    u.ShowWindow.argtypes = [H, ctypes.c_int]
    u.SetWindowPos.argtypes = [H, H, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, U]
    u.DestroyWindow.argtypes = [H]
    u.SetTimer.argtypes = [H, ctypes.c_size_t, U, ctypes.c_void_p]
    u.SetTimer.restype = ctypes.c_size_t
    u.GetMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), H, U, U]
    u.TranslateMessage.argtypes = [ctypes.POINTER(wintypes.MSG)]
    u.DispatchMessageW.argtypes = [ctypes.POINTER(wintypes.MSG)]
    u.DispatchMessageW.restype = LRESULT
    u.BeginPaint.argtypes = [H, ctypes.POINTER(PAINTSTRUCT)]
    u.BeginPaint.restype = wintypes.HDC
    u.EndPaint.argtypes = [H, ctypes.POINTER(PAINTSTRUCT)]
    u.GetClientRect.argtypes = [H, ctypes.POINTER(wintypes.RECT)]
    u.FillRect.argtypes = [wintypes.HDC, ctypes.POINTER(wintypes.RECT), wintypes.HBRUSH]
    u.DrawTextW.argtypes = [wintypes.HDC, wintypes.LPCWSTR, ctypes.c_int,
                            ctypes.POINTER(wintypes.RECT), U]
    u.LoadCursorW.argtypes = [wintypes.HINSTANCE, wintypes.LPVOID]
    u.LoadCursorW.restype = wintypes.HANDLE
    u.SystemParametersInfoW.argtypes = [U, U, ctypes.c_void_p, U]
    g.CreateFontW.argtypes = [ctypes.c_int] * 5 + [wintypes.DWORD] * 8 + [wintypes.LPCWSTR]
    g.CreateFontW.restype = wintypes.HFONT
    g.CreateSolidBrush.argtypes = [wintypes.COLORREF]
    g.CreateSolidBrush.restype = wintypes.HBRUSH
    g.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
    g.SelectObject.restype = wintypes.HGDIOBJ
    g.SetBkMode.argtypes = [wintypes.HDC, ctypes.c_int]
    g.SetTextColor.argtypes = [wintypes.HDC, wintypes.COLORREF]
    g.DeleteObject.argtypes = [wintypes.HGDIOBJ]
    k.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
    k.GetModuleHandleW.restype = wintypes.HMODULE
    return u, g, k


def _rgb(r: int, gr: int, b: int) -> int:
    return r | (gr << 8) | (b << 16)


def close_existing(u) -> int:
    """이미 떠 있는 이 프로그램의 팝업을 닫는다. 닫으라고 보낸 개수."""
    n = 0
    for _ in range(10):  # 비정상적으로 많아도 끝나게
        hwnd = u.FindWindowW(CLASS_NAME, None)
        if not hwnd:
            break
        u.PostMessageW(hwnd, WM_CLOSE, 0, 0)
        u.DestroyWindow(hwnd)  # 다른 프로세스 창이면 실패하지만 WM_CLOSE로 닫힌다
        n += 1
        if u.FindWindowW(CLASS_NAME, None) == hwnd:
            break  # 아직 처리 전 — 더 돌지 않음
    return n


def show(title: str, body: str, hint: str, seconds: int = DEFAULT_SECONDS, *, visible: bool = True) -> int:
    """팝업을 띄우고 닫힐 때까지 메시지 루프를 돈다. visible=False는 점검용(바로 닫음)."""
    u, g, k = _api()
    hinst = k.GetModuleHandleW(None)
    if visible:
        close_existing(u)

    bg = g.CreateSolidBrush(_rgb(255, 248, 220))
    bar = g.CreateSolidBrush(_rgb(200, 60, 40))
    f_title = g.CreateFontW(-20, 0, 0, 0, 700, 0, 0, 0, 1, 0, 0, 5, 0, "Malgun Gothic")
    f_body = g.CreateFontW(-16, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, "Malgun Gothic")
    f_hint = g.CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, "Malgun Gothic")

    def text(hdc, s, font, color, rect, flags):
        g.SelectObject(hdc, font)
        g.SetTextColor(hdc, color)
        u.DrawTextW(hdc, s, -1, ctypes.byref(rect), flags | DT_NOPREFIX)

    def wndproc(hwnd, msg, wparam, lparam):
        if msg == WM_PAINT:
            ps = PAINTSTRUCT()
            hdc = u.BeginPaint(hwnd, ctypes.byref(ps))
            rc = wintypes.RECT()
            u.GetClientRect(hwnd, ctypes.byref(rc))
            u.FillRect(hdc, ctypes.byref(rc), bg)
            u.FillRect(hdc, ctypes.byref(wintypes.RECT(0, 0, 6, rc.bottom)), bar)
            g.SetBkMode(hdc, TRANSPARENT)
            text(hdc, title, f_title, _rgb(150, 30, 20),
                 wintypes.RECT(20, 12, rc.right - 12, 42), DT_SINGLELINE)
            text(hdc, body, f_body, _rgb(30, 30, 30),
                 wintypes.RECT(20, 48, rc.right - 12, rc.bottom - 34), DT_WORDBREAK)
            text(hdc, hint + "   (클릭하면 닫힘)", f_hint, _rgb(100, 100, 100),
                 wintypes.RECT(20, rc.bottom - 28, rc.right - 12, rc.bottom - 6), DT_SINGLELINE)
            u.EndPaint(hwnd, ctypes.byref(ps))
            return 0
        if msg == WM_MOUSEACTIVATE:
            return MA_NOACTIVATE  # 클릭해도 활성화(포커스 이동) 안 함
        if msg in (WM_LBUTTONUP, WM_TIMER):
            u.DestroyWindow(hwnd)
            return 0
        if msg == WM_DESTROY:
            u.PostQuitMessage(0)
            return 0
        return u.DefWindowProcW(hwnd, msg, wparam, lparam)

    proc = WNDPROC(wndproc)  # 참조 유지(가비지 수집 방지)
    wc = WNDCLASSW()
    wc.lpfnWndProc = proc
    wc.hInstance = hinst
    wc.hCursor = u.LoadCursorW(None, ctypes.c_void_p(IDC_HAND))
    wc.lpszClassName = CLASS_NAME
    u.RegisterClassW(ctypes.byref(wc))  # 이미 등록돼 있으면 0 — 그대로 진행

    work = wintypes.RECT()
    if not u.SystemParametersInfoW(SPI_GETWORKAREA, 0, ctypes.byref(work), 0):
        work = wintypes.RECT(0, 0, 1280, 720)
    x, y = popup_position((work.left, work.top, work.right, work.bottom))

    hwnd = u.CreateWindowExW(WS_EX_TOPMOST | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW, CLASS_NAME, title,
                             WS_POPUP | WS_BORDER, x, y, WIDTH, HEIGHT, None, None, hinst, None)
    if not hwnd:
        return 2
    if visible:
        u.ShowWindow(hwnd, SW_SHOWNOACTIVATE)
        u.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE)
        u.SetTimer(hwnd, TIMER_ID, max(1, int(seconds)) * 1000, None)
    else:
        u.DestroyWindow(hwnd)

    msg = wintypes.MSG()
    while u.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
        u.TranslateMessage(ctypes.byref(msg))
        u.DispatchMessageW(ctypes.byref(msg))
    for obj in (bg, bar, f_title, f_body, f_hint):
        g.DeleteObject(obj)
    return 0


def main(argv: list[str]) -> int:
    if "--selftest" in argv:
        return show("점검", "점검", "점검", visible=False)
    try:
        seconds = int(os.environ.get("CALSYNC_POPUP_SECONDS", DEFAULT_SECONDS))
    except ValueError:
        seconds = DEFAULT_SECONDS
    return show(
        os.environ.get("CALSYNC_NOTIFY_TITLE", "캘린더 동기화 알림"),
        os.environ.get("CALSYNC_NOTIFY_BODY", ""),
        os.environ.get("CALSYNC_NOTIFY_HINT", ""),
        seconds,
    )


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
