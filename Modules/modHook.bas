Attribute VB_Name = "modHook"
Option Explicit

Private Declare Function SetWindowLong Lib "USER32.DLL" Alias "SetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function CallWindowProc Lib "USER32.DLL" Alias "CallWindowProcW" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Const GWL_WNDPROC   As Long = -4
Private Const WM_HOTKEY     As Long = &H312
Private WindowProc          As Long

Public Function SetHook(ByVal hWnd As Long) As Long
    WindowProc = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf CallbackMessage)
End Function

Public Function UnHook(ByVal hWnd As Long) As Long
    SetWindowLong hWnd, GWL_WNDPROC, WindowProc
End Function
Private Function CallbackMessage(ByVal wHwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If wMsg = WM_HOTKEY Then
        Call Actions(wParam)
    End If
    CallbackMessage = CallWindowProc(WindowProc, wHwnd, wMsg, wParam, lParam)
End Function
