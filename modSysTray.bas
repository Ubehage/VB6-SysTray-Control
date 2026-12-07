Attribute VB_Name = "modSysTray"
Option Explicit

Private Const NOTIFYICONDATA_V1_SIZE As Long = 88
Private Const NOTIFYICONDATA_V2_SIZE As Long = 488
Private Const NOTIFYICONDATA_V3_SIZE As Long = 504

Public Type GUID
  Data1 As Long
  Data2 As Integer
  Data3 As Integer
  Data4(7) As Byte
End Type

' SysTray objects. TrayOwner holds ObjPtr() of the object. This is a weak reference,
' so the object can terminate normally; it removes itself in Class_Terminate.
' TrayOwnerID is the object's tray icon ID (uID). IDs are never reused.
Dim TrayClasses As Long
Dim TrayOwner() As Long
Dim TrayOwnerID() As Long
Dim LastTrayID As Long

' Subclassed windows. Several SysTray objects may share one window,
' so each window is reference counted and only un-subclassed by the last user.
Dim TrayWnds As Long
Dim TrayWnd() As Long
Dim TrayWndOldProc() As Long
Dim TrayWndRefs() As Long

' Hover tracking. The tray only reports WM_MOUSEMOVE, so a timer checks where the cursor is
' to make MouseHover and MouseLeave. TrayTimer is the running timer of each SysTray object (0 = none).
Private Const HOVER_CHECK_MS As Long = 100
Private Const SPI_GETMOUSEHOVERTIME As Long = &H66
Dim TrayTimer() As Long
Dim IconRectState As Long   ' 0 = not checked yet, 1 = Shell_NotifyIconGetRect exists, 2 = it does not

Private Type POINTAPI
  X As Long
  Y As Long
End Type

Private Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Type NOTIFYICONIDENTIFIER
  cbSize As Long
  hWnd As Long
  uID As Long
  guidItem As GUID
End Type

' Explorer sends "TaskbarCreated" to all top-level windows when it (re)starts. The tray is then
' empty, so every icon that should be there is added again.
Private Const MSGFLT_ADD As Long = 1
Dim WM_TASKBARCREATED As Long

Private Declare Function DefWindowProc Lib "user32" Alias "DefWindowProcA" (ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function RegisterWindowMessage Lib "user32" Alias "RegisterWindowMessageA" (ByVal lpString As String) As Long
' Windows Vista and later only: check with GetProcAddress before calling it.
Private Declare Function ChangeWindowMessageFilter Lib "user32" (ByVal Msg As Long, ByVal dwFlag As Long) As Long
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uAction As Long, ByVal uParam As Long, lpvParam As Any, ByVal fuWinIni As Long) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
' Windows 7 and later only: check IconRectState before calling it.
Private Declare Function Shell_NotifyIconGetRect Lib "shell32" (Identifier As NOTIFYICONIDENTIFIER, IconLocation As RECT) As Long

' Adds a SysTray object and returns its new, unique tray ID.
Public Function AddTrayClass(OwnerPtr As Long) As Long
  If (TrayClasses Mod 10) = 0 Then
    ReDim Preserve TrayOwner(1 To (TrayClasses + 10)) As Long
    ReDim Preserve TrayOwnerID(1 To (TrayClasses + 10)) As Long
    ReDim Preserve TrayTimer(1 To (TrayClasses + 10)) As Long
  End If
  LastTrayID = (LastTrayID + 1)
  TrayClasses = (TrayClasses + 1)
  TrayOwner(TrayClasses) = OwnerPtr
  TrayOwnerID(TrayClasses) = LastTrayID
  TrayTimer(TrayClasses) = 0
  AddTrayClass = LastTrayID
End Function

Public Sub RemoveTrayClass(TrayID As Long)
  Dim i As Long
  Dim j As Long
  j = GetTrayClassIndexFromID(TrayID)
  If Not j = 0 Then
    If Not TrayTimer(j) = 0 Then
      Call KillTimer(0, TrayTimer(j))
    End If
    For i = j To (TrayClasses - 1)
      TrayOwner(i) = TrayOwner((i + 1))
      TrayOwnerID(i) = TrayOwnerID((i + 1))
      TrayTimer(i) = TrayTimer((i + 1))
    Next
    TrayOwner(TrayClasses) = 0
    TrayOwnerID(TrayClasses) = 0
    TrayTimer(TrayClasses) = 0
    TrayClasses = (TrayClasses - 1)
    If (TrayClasses Mod 10) = 0 Then
      If TrayClasses = 0 Then
        Erase TrayOwner
        Erase TrayOwnerID
        Erase TrayTimer
      Else
        ReDim Preserve TrayOwner(1 To TrayClasses) As Long
        ReDim Preserve TrayOwnerID(1 To TrayClasses) As Long
        ReDim Preserve TrayTimer(1 To TrayClasses) As Long
      End If
    End If
  End If
End Sub

Public Function GetSysTraySize() As Long
  Select Case True
    Case IsShellVersion(6)
      GetSysTraySize = NOTIFYICONDATA_V3_SIZE
    Case IsShellVersion(5)
      GetSysTraySize = NOTIFYICONDATA_V2_SIZE
    Case Else
      GetSysTraySize = NOTIFYICONDATA_V1_SIZE
  End Select
End Function

Private Function GetTrayClassIndexFromID(TrayID As Long) As Long
  Dim i As Long
  For i = 1 To TrayClasses
    If TrayOwnerID(i) = TrayID Then
      GetTrayClassIndexFromID = i
      Exit For
    End If
  Next
End Function

Private Function GetTrayWndIndex(hWnd As Long) As Long
  Dim i As Long
  For i = 1 To TrayWnds
    If TrayWnd(i) = hWnd Then
      GetTrayWndIndex = i
      Exit For
    End If
  Next
End Function

' Subclasses hWnd, or adds a reference if it is already subclassed.
' Every successful call must be matched by one call to UnsubclassTrayWindow.
Public Function SubclassTrayWindow(hWnd As Long) As Boolean
  Dim w As Long
  Dim OldProc As Long
  If hWnd = 0 Then Exit Function
  RegisterTaskbarCreated
  w = GetTrayWndIndex(hWnd)
  If Not w = 0 Then
    TrayWndRefs(w) = (TrayWndRefs(w) + 1)
    SubclassTrayWindow = True
    Exit Function
  End If
  OldProc = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf TrayProc)
  If OldProc = 0 Then Exit Function
  TrayWnds = (TrayWnds + 1)
  ReDim Preserve TrayWnd(1 To TrayWnds) As Long
  ReDim Preserve TrayWndOldProc(1 To TrayWnds) As Long
  ReDim Preserve TrayWndRefs(1 To TrayWnds) As Long
  TrayWnd(TrayWnds) = hWnd
  TrayWndOldProc(TrayWnds) = OldProc
  TrayWndRefs(TrayWnds) = 1
  SubclassTrayWindow = True
End Function

' Removes one reference to hWnd. The subclass is removed when the last reference is released.
Public Sub UnsubclassTrayWindow(hWnd As Long)
  Dim i As Long
  Dim w As Long
  w = GetTrayWndIndex(hWnd)
  If w = 0 Then Exit Sub
  TrayWndRefs(w) = (TrayWndRefs(w) - 1)
  If TrayWndRefs(w) > 0 Then Exit Sub
  Call SetWindowLong(hWnd, GWL_WNDPROC, TrayWndOldProc(w))
  For i = w To (TrayWnds - 1)
    TrayWnd(i) = TrayWnd((i + 1))
    TrayWndOldProc(i) = TrayWndOldProc((i + 1))
    TrayWndRefs(i) = TrayWndRefs((i + 1))
  Next
  TrayWnds = (TrayWnds - 1)
  If TrayWnds = 0 Then
    Erase TrayWnd
    Erase TrayWndOldProc
    Erase TrayWndRefs
  Else
    ReDim Preserve TrayWnd(1 To TrayWnds) As Long
    ReDim Preserve TrayWndOldProc(1 To TrayWnds) As Long
    ReDim Preserve TrayWndRefs(1 To TrayWnds) As Long
  End If
End Sub

Private Sub RegisterTaskbarCreated()
  If WM_TASKBARCREATED = 0 Then
    WM_TASKBARCREATED = RegisterWindowMessage("TaskbarCreated")
    ' Since Vista an elevated program only gets this message from Explorer if it allows it.
    If Not GetProcAddress(LoadLibrary("user32.dll"), "ChangeWindowMessageFilter") = 0 Then
      Call ChangeWindowMessageFilter(WM_TASKBARCREATED, MSGFLT_ADD)
    End If
  End If
End Sub

' Adds the icons of hWnd to the tray again after Explorer has restarted.
Private Sub RestoreTrayIcons(ByVal hWnd As Long)
  Dim IDs() As Long
  Dim n As Long
  Dim i As Long
  Dim j As Long
  Dim Owner As SysTray
  If TrayClasses = 0 Then Exit Sub
  ' Work on a copy of the IDs: an object whose icon can't be added again releases its
  ' window, and its event handlers may create or destroy objects.
  n = TrayClasses
  ReDim IDs(1 To n) As Long
  For i = 1 To n
    IDs(i) = TrayOwnerID(i)
  Next
  For i = 1 To n
    j = GetTrayClassIndexFromID(IDs(i))
    If Not j = 0 Then
      Set Owner = SysTrayFromPtr(TrayOwner(j))
      If Owner.hWndParent = hWnd Then
        Owner.TaskbarCreated
      End If
      Set Owner = Nothing
    End If
  Next
End Sub

' Starts the hover timer of a SysTray object. Returns False if no timer could be started.
Public Function StartHoverTimer(TrayID As Long) As Boolean
  Dim i As Long
  i = GetTrayClassIndexFromID(TrayID)
  If i = 0 Then Exit Function
  If TrayTimer(i) = 0 Then
    TrayTimer(i) = SetTimer(0, 0, HOVER_CHECK_MS, AddressOf HoverTimerProc)
  End If
  StartHoverTimer = Not (TrayTimer(i) = 0)
End Function

Public Sub StopHoverTimer(TrayID As Long)
  Dim i As Long
  i = GetTrayClassIndexFromID(TrayID)
  If i = 0 Then Exit Sub
  If Not TrayTimer(i) = 0 Then
    Call KillTimer(0, TrayTimer(i))
    TrayTimer(i) = 0
  End If
End Sub

' The system's mouse hover time in milliseconds (400 unless the user changed it).
Public Function GetHoverTime() As Long
  If SystemParametersInfo(SPI_GETMOUSEHOVERTIME, 0, GetHoverTime, 0) = 0 Then GetHoverTime = 400
  If GetHoverTime <= 0 Then GetHoverTime = 400
End Function

' Returns the cursor position in X and Y, and whether it is over the icon:
' 1 = over it, 0 = not over it, -1 = unknown (before Windows 7, or Windows can't tell where the icon is).
Public Function CursorOverIcon(ByVal hWnd As Long, ByVal TrayID As Long, X As Long, Y As Long) As Long
  Dim pt As POINTAPI
  Dim nii As NOTIFYICONIDENTIFIER
  Dim rc As RECT
  Call GetCursorPos(pt)
  X = pt.X
  Y = pt.Y
  CursorOverIcon = -1
  If IconRectState = 0 Then
    If GetProcAddress(LoadLibrary("shell32.dll"), "Shell_NotifyIconGetRect") = 0 Then
      IconRectState = 2
    Else
      IconRectState = 1
    End If
  End If
  If IconRectState = 1 Then
    nii.cbSize = Len(nii)
    nii.hWnd = hWnd
    nii.uID = TrayID
    If Shell_NotifyIconGetRect(nii, rc) = 0 Then
      If (X >= rc.Left And X < rc.Right And Y >= rc.Top And Y < rc.Bottom) Then
        CursorOverIcon = 1
      Else
        CursorOverIcon = 0
      End If
    End If
  End If
End Function

Public Sub HoverTimerProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
  Dim i As Long
  Dim Owner As SysTray
  For i = 1 To TrayClasses
    If TrayTimer(i) = idEvent Then Exit For
  Next
  If i > TrayClasses Then
    ' Nobody owns this timer any more.
    Call KillTimer(0, idEvent)
    Exit Sub
  End If
  ' A counted reference, as in TrayEvent: the event handler may destroy the object.
  Set Owner = SysTrayFromPtr(TrayOwner(i))
  Owner.HoverTick
  Set Owner = Nothing
End Sub

' Returns a normal (counted) reference from a weak ObjPtr() reference.
Private Function SysTrayFromPtr(ByVal Ptr As Long) As SysTray
  Dim tmpObject As SysTray
  CopyMemory tmpObject, Ptr, 4&
  Set SysTrayFromPtr = tmpObject
  CopyMemory tmpObject, 0&, 4&
End Function

' Raises the event for a tray message. Returns False if the icon (TrayID on hWnd) is not ours.
Private Function TrayEvent(ByVal hWnd As Long, ByVal TrayID As Long, ByVal TrayMessage As Long) As Boolean
  Dim i As Long
  Dim Owner As SysTray
  Dim EventToDo As EVENT_Constants
  i = GetTrayClassIndexFromID(TrayID)
  If i = 0 Then Exit Function
  ' Hold a counted reference while the event runs: the event handler may destroy or create
  ' SysTray objects, which changes the arrays, so no array element is used after this line.
  Set Owner = SysTrayFromPtr(TrayOwner(i))
  If Owner.hWndParent = hWnd Then
    TrayEvent = True
    Select Case TrayMessage
      Case WM_MOUSEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_LBUTTONDBLCLK, _
           WM_MBUTTONDOWN, WM_MBUTTONUP, WM_MBUTTONDBLCLK, _
           WM_RBUTTONDOWN, WM_RBUTTONUP, WM_RBUTTONDBLCLK, _
           WM_MOUSEHOVER, WM_MOUSELEAVE, NIN_BALLOONUSERCLICK, NIN_BALLOONTIMEOUT
        ' EVENT_Constants has the same values as these messages.
        EventToDo = TrayMessage
        Owner.DoThisEvent EventToDo
    End Select
  End If
  Set Owner = Nothing
End Function

Public Function TrayProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim w As Long
  Dim OldProc As Long
  If uMsg = WM_MYHOOK Then
    If TrayEvent(hWnd, wParam, lParam) Then
      TrayProc = 0
      Exit Function
    End If
  ElseIf uMsg = WM_TASKBARCREATED Then
    If Not uMsg = 0 Then
      ' Pass it on to the form too, which may use it itself. Get the old window procedure
      ' first: if no icon of this window could be added again, the subclass is removed.
      w = GetTrayWndIndex(hWnd)
      If Not w = 0 Then OldProc = TrayWndOldProc(w)
      RestoreTrayIcons hWnd
      If Not OldProc = 0 Then
        TrayProc = CallWindowProc(OldProc, hWnd, uMsg, wParam, lParam)
      Else
        TrayProc = DefWindowProc(hWnd, uMsg, wParam, lParam)
      End If
      Exit Function
    End If
  End If
  ' Look the window up again: the event handler may have removed the subclass.
  w = GetTrayWndIndex(hWnd)
  If Not w = 0 Then
    TrayProc = CallWindowProc(TrayWndOldProc(w), hWnd, uMsg, wParam, lParam)
  Else
    TrayProc = DefWindowProc(hWnd, uMsg, wParam, lParam)
  End If
End Function
