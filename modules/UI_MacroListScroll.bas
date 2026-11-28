Attribute VB_Name = "UI_MacroListScroll"
Option Explicit

' Thread-local mouse hook for the macro manager only. Never hooks other apps.
Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal hookId As Long, ByVal callback As LongPtr, ByVal instance As LongPtr, ByVal threadId As Long) As LongPtr
Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hook As LongPtr) As Long
Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hook As LongPtr, ByVal code As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal window As LongPtr, ByRef processId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetAncestor Lib "user32" (ByVal window As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function ScreenToClient Lib "user32" (ByVal window As LongPtr, ByRef point As SCROLL_POINT) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal window As LongPtr, ByRef rect As SCROLL_RECT) As Long
Private Declare PtrSafe Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal action As Long, ByVal param As Long, ByRef value As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef destination As Any, ByRef source As Any, ByVal length As LongPtr)

Private Type SCROLL_POINT
    X As Long
    Y As Long
End Type

Private Type SCROLL_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Const WH_MOUSE As Long = 7
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const GA_ROOT As Long = 2
Private Const SPI_GETWHEELSCROLLLINES As Long = &H68
Private m_Hook As LongPtr
Private m_Window As LongPtr
Private m_Owner As Object
Private m_InCallback As Boolean

Public Sub AttachMacroListWheel(ByVal owner As Object, ByVal windowCaption As String)
    Dim window As LongPtr
    Dim threadId As Long
    Dim processId As Long

    window = FindUserFormWindow(windowCaption)
    If window = 0 Then Exit Sub
    If m_Hook <> 0 And m_Window = window Then Exit Sub
    DetachMacroListWheel
    threadId = GetWindowThreadProcessId(window, processId)
    If threadId = 0 Or processId <> GetCurrentProcessId() Then Exit Sub
    Set m_Owner = owner
    m_Window = window
    m_Hook = SetWindowsHookEx(WH_MOUSE, AddressOf MacroListMouseHook, 0, threadId)
    If m_Hook = 0 Then DetachMacroListWheel
End Sub

Public Sub DetachMacroListWheel()
    If m_Hook <> 0 Then UnhookWindowsHookEx m_Hook
    m_Hook = 0
    m_Window = 0
    Set m_Owner = Nothing
End Sub

Public Function MacroListMouseHook(ByVal code As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim point As SCROLL_POINT
    Dim rect As SCROLL_RECT
    Dim target As LongPtr
    Dim mouseData As Long
    Dim delta As Long
    Dim lines As Long
    Dim handled As Boolean

    On Error GoTo PassThrough
    If code <> 0 Or wParam <> WM_MOUSEWHEEL Or m_InCallback Then GoTo PassThrough
    If m_Owner Is Nothing Or m_Window = 0 Then GoTo PassThrough
    If GetAncestor(GetForegroundWindow(), GA_ROOT) <> m_Window Then GoTo PassThrough
    CopyMemory point, ByVal lParam, 8
#If Win64 Then
    CopyMemory target, ByVal lParam + 8, 8
    CopyMemory mouseData, ByVal lParam + 32, 4
#Else
    CopyMemory target, ByVal lParam + 8, 4
    CopyMemory mouseData, ByVal lParam + 20, 4
#End If
    If GetAncestor(target, GA_ROOT) <> m_Window Then GoTo PassThrough
    If ScreenToClient(m_Window, point) = 0 Then GoTo PassThrough
    If GetClientRect(m_Window, rect) = 0 Then GoTo PassThrough
    delta = (mouseData And &H7FFF0000) \ &H10000
    If mouseData < 0 Then delta = delta - 32768
    lines = 3
    SystemParametersInfo SPI_GETWHEELSCROLLLINES, 0, lines, 0
    m_InCallback = True
    handled = m_Owner.HandleListMouseWheel(point.X, point.Y, rect.Right, rect.Bottom, delta, lines)
    m_InCallback = False
    If handled Then
        MacroListMouseHook = 1
        Exit Function
    End If

PassThrough:
    m_InCallback = False
    MacroListMouseHook = CallNextHookEx(m_Hook, code, wParam, lParam)
End Function
