# -*- coding: utf-8 -*-
"""Windows 管理员权限窗口文件拖放（UIPI 放行与 WM_DROPFILES 解析）系统交互服务。"""

import ctypes
from ctypes import wintypes
import sys
from typing import List


kWmDropFiles: int = 0x0233
kWmCopyData: int = 0x004A
kWmCopyGlobalData: int = 0x0049
kMsgFltAllow: int = 1


class _WinMsg(ctypes.Structure):
    """Win32 MSG 结构体最小映射，用于 PyQt5 nativeEvent 解包。"""

    _fields_ = [
        ("hwnd", wintypes.HWND),
        ("message", wintypes.UINT),
        ("wParam", wintypes.WPARAM),
        ("lParam", wintypes.LPARAM),
        ("time", wintypes.DWORD),
        ("pt", wintypes.POINT),
    ]


class WinAdminDropService:
    """封装 Windows 管理员权限检测与 UIPI 下的 WM_DROPFILES 文件拖放恢复逻辑。"""

    @staticmethod
    def IsRunningAsAdmin() -> bool:
        """检测当前进程是否以 Windows 管理员权限运行；非 Windows 平台返回 False。"""
        if not sys.platform.startswith("win"):
            return False
        try:
            return bool(ctypes.windll.shell32.IsUserAnAdmin())
        except Exception:
            return False

    @staticmethod
    def EnableAdminFileDropForHwnd(InHwnd: int) -> bool:
        """
        Description:
            为以管理员权限运行的顶层窗口恢复从普通权限资源管理器拖入文件的能力：
            先撤销 Qt 默认注册的 OLE IDropTarget（OLE 拖放会被 UIPI 拦截），再通过官方
            ChangeWindowMessageFilterEx 放行 WM_DROPFILES/WM_COPYDATA/WM_COPYGLOBALDATA，
            最后启用 DragAcceptFiles 以在 nativeEvent 中接收 WM_DROPFILES。
        Arguments:
            InHwnd - Supplies: int，目标窗口的原生 Win32 句柄（HWND）。
        Return:
            bool，全部 Win32 注册步骤成功返回 True，非 Windows 或失败返回 False。
        Environment:
            必须在主界面线程、窗口已创建原生句柄后（如 showEvent）调用。
        """
        if not sys.platform.startswith("win") or InHwnd <= 0:
            return False
        try:
            HwndVal = wintypes.HWND(InHwnd)
            Ole32 = ctypes.windll.ole32
            User32 = ctypes.windll.user32
            Shell32 = ctypes.windll.shell32

            # 撤销 Qt 注册的 OLE DropTarget，避免系统走被 UIPI 拦截的 COM DoDragDrop 通道
            Ole32.RevokeDragDrop.argtypes = [wintypes.HWND]
            Ole32.RevokeDragDrop.restype = ctypes.c_long
            Ole32.RevokeDragDrop(HwndVal)

            # 按官方文档放行拖放所需的 3 个 Win32 窗口消息
            ChangeFilterEx = getattr(User32, "ChangeWindowMessageFilterEx", None)
            if ChangeFilterEx is not None:
                ChangeFilterEx.argtypes = [
                    wintypes.HWND,
                    wintypes.UINT,
                    wintypes.DWORD,
                    ctypes.c_void_p,
                ]
                ChangeFilterEx.restype = wintypes.BOOL
                for MsgId in (kWmDropFiles, kWmCopyData, kWmCopyGlobalData):
                    ChangeFilterEx(HwndVal, MsgId, kMsgFltAllow, None)

            Shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
            Shell32.DragAcceptFiles.restype = None
            Shell32.DragAcceptFiles(HwndVal, True)
            return True
        except Exception:
            return False

    @staticmethod
    def TryExtractDroppedFilesFromNativeMessage(InEventType: bytes, InMessage: object) -> List[str]:
        """
        Description:
            在 PyQt5 nativeEvent 中识别 Win32 WM_DROPFILES 消息并提取全部 Unicode 本地文件路径，
            内部确保成对调用 DragFinish 释放系统 HDROP 句柄防止内存泄漏。
        Arguments:
            InEventType - Supplies: bytes，Qt nativeEvent 传入的事件类型标识（如 b'windows_generic_MSG'）。
            InMessage - Supplies: object，Qt nativeEvent 传入的 sip.voidptr 消息指针。
        Return:
            List[str]，若命中 WM_DROPFILES 返回解析出的路径列表；非该消息返回空列表。
        Environment:
            仅在 Windows 主界面线程的 nativeEvent 中调用。
        """
        if not sys.platform.startswith("win"):
            return []
        if InEventType not in (b"windows_generic_MSG", b"windows_dispatcher_MSG"):
            return []
        try:
            MsgPtr: int = int(InMessage)  # type: ignore[arg-type]
            if MsgPtr == 0:
                return []
            MsgObj = _WinMsg.from_address(MsgPtr)
            if MsgObj.message != kWmDropFiles:
                return []

            HDrop = ctypes.c_void_p(MsgObj.wParam)
            Shell32 = ctypes.windll.shell32
            Shell32.DragQueryFileW.argtypes = [
                ctypes.c_void_p,
                wintypes.UINT,
                wintypes.LPWSTR,
                wintypes.UINT,
            ]
            Shell32.DragQueryFileW.restype = wintypes.UINT
            Shell32.DragFinish.argtypes = [ctypes.c_void_p]
            Shell32.DragFinish.restype = None

            Paths: List[str] = []
            try:
                FileCount: int = Shell32.DragQueryFileW(HDrop, 0xFFFFFFFF, None, 0)
                for Idx in range(FileCount):
                    CharLen: int = Shell32.DragQueryFileW(HDrop, Idx, None, 0)
                    if CharLen <= 0:
                        continue
                    Buf = ctypes.create_unicode_buffer(CharLen + 1)
                    Shell32.DragQueryFileW(HDrop, Idx, Buf, CharLen + 1)
                    if Buf.value:
                        Paths.append(Buf.value)
            finally:
                Shell32.DragFinish(HDrop)
            return Paths
        except Exception:
            return []
