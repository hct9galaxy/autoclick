Attribute VB_Name = "modHotkeys"
Option Explicit

Private Declare Function RegisterHotKey Lib "user32" (ByVal hWnd As Long, ByVal id As Long, ByVal fsModifiers As Long, ByVal vk As Long) As Long
Private Declare Function UnregisterHotKey Lib "user32" (ByVal hWnd As Long, ByVal id As Long) As Long

Public Enum ModifierConst
    Alt = &H1
    Ctrl = &H2
    Shift = &H4
    CtrlAlt = &H3
    CtrlShift = &H6
    AltShift = &H5
    CtrlAltShift = &H7
End Enum
Public Const WM_HOTKEY = &H312
Private HotkeyID As Long

Public Function RegHotkey(ByVal hWnd As Long, fsModifiers As ModifierConst, ByVal vKey As Long) As Long
    HotkeyID = HotkeyID + 1
    RegHotkey = RegisterHotKey(hWnd, HotkeyID, fsModifiers, vKey)
End Function

Public Function UnRegHotkey(ByVal hWnd As Long)
    Dim i As Byte
    For i = 1 To HotkeyID
        UnregisterHotKey hWnd, i
    Next i
    HotkeyID = 0
End Function

Public Sub Actions(ByVal IDHotkey As Byte)
    Select Case IDHotkey
        Case 1: GetMousePos
        Case 2: frmMain.Show
        Case 3: frmMain.Hide
    End Select
End Sub
