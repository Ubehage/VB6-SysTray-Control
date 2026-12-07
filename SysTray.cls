VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SysTray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim m_Icon As IPictureDisp
Dim m_Tip As String
Dim m_hWndParent As Long
Dim m_InTray As Boolean

' Unique tray icon ID (uID), given by modSysTray.
Dim m_TrayID As Long

Dim niData As NOTIFYICONDATA

' Hover tracking (see TrackMouse and HoverTick).
Dim m_Tracking As Boolean
Dim m_HoverRaised As Boolean
Dim m_NotifyX As Long
Dim m_NotifyY As Long
Dim m_RestX As Long
Dim m_RestY As Long
Dim m_RestSince As Long
Dim m_Misses As Long

Private Declare Function GetTickCount Lib "kernel32" () As Long

Public Event MouseMove()
Public Event LeftMouseDown()
Public Event LeftMouseUp()
Public Event LeftMouseDblClick()
Public Event MiddleMouseDown()
Public Event MiddleMouseUp()
Public Event MiddleMouseDblClick()
Public Event RightMouseDown()
Public Event RightMouseUp()
Public Event RightMouseDblClick()
Public Event MouseHover()
Public Event MouseLeave()
Public Event BalloonTipClick()
Public Event BalloonTipTimeout()

Public Property Get Icon() As IPictureDisp
  Set Icon = m_Icon
End Property
Public Property Get Tip() As String
  Tip = m_Tip
End Property
Public Property Get hWndParent() As Long
  hWndParent = m_hWndParent
End Property
Public Property Get InTray() As Boolean
  InTray = m_InTray
End Property
Friend Property Get TrayID() As Long
  TrayID = m_TrayID
End Property
Public Property Let Icon(New_Icon As IPictureDisp)
  SetIcon New_Icon
End Property
Public Property Set Icon(New_Icon As IPictureDisp)
  SetIcon New_Icon
End Property
Public Property Let Tip(New_Tip As String)
  If Not m_Tip = New_Tip Then
    m_Tip = New_Tip
    If m_InTray Then
      ChangeTrayTip
    End If
  End If
End Property
Public Property Let hWndParent(New_hWndParent As Long)
  Dim WasInTray As Boolean
  If Not m_hWndParent = New_hWndParent Then
    ' Move the icon to the new window.
    WasInTray = m_InTray
    If WasInTray Then
      RemoveFromTray
    End If
    m_hWndParent = New_hWndParent
    If WasInTray Then
      m_InTray = PutInTray
    End If
  End If
End Property
Public Property Let InTray(New_InTray As Boolean)
  If New_InTray Then
    If Not m_InTray Then
      m_InTray = PutInTray
    End If
  Else
    If m_InTray Then
      RemoveFromTray
    End If
  End If
End Property

Public Sub ShowBalloonTip(Title As String, Text As String)
  If m_InTray Then
    With niData
      .uFlags = NIF_INFO
      .uTimeoutAndVersion = 30000
      .dwInfoFlags = NIIF_INFO
      .szInfoTitle = FixedText(Title, Len(.szInfoTitle))
      .szInfo = FixedText(Text, Len(.szInfo))
    End With
    Shell_NotifyIcon NIM_MODIFY, niData
  End If
End Sub

Friend Sub DoThisEvent(EventToDo As EVENT_Constants)
  Select Case EventToDo
    Case EVENT_Constants.eMouseMove
      TrackMouse
      RaiseEvent MouseMove
    Case EVENT_Constants.eLeftMouseDown
      RaiseEvent LeftMouseDown
    Case EVENT_Constants.eLeftMouseUp
      RaiseEvent LeftMouseUp
    Case EVENT_Constants.eLeftMouseDblClick
      RaiseEvent LeftMouseDblClick
    Case EVENT_Constants.eMiddleMouseDown
      RaiseEvent MiddleMouseDown
    Case EVENT_Constants.eMiddleMouseUp
      RaiseEvent MiddleMouseUp
    Case EVENT_Constants.eMiddleMouseDblClick
      RaiseEvent MiddleMouseDblClick
    Case EVENT_Constants.eRightMouseDown
      RaiseEvent RightMouseDown
    Case EVENT_Constants.eRightMouseUp
      RaiseEvent RightMouseUp
    Case EVENT_Constants.eRightMouseDblClick
      RaiseEvent RightMouseDblClick
    Case EVENT_Constants.eMouseHover
      RaiseEvent MouseHover
    Case EVENT_Constants.eMouseLeave
      RaiseEvent MouseLeave
    Case EVENT_Constants.eBalloonTipClicked
      RaiseEvent BalloonTipClick
    Case EVENT_Constants.eBalloonTipTimedOut
      RaiseEvent BalloonTipTimeout
  End Select
End Sub

' The tray reports only mouse moves over the icon. The first move starts a timer (HoverTick)
' that raises MouseHover once the cursor rests on the icon for the system hover time,
' and MouseLeave when the cursor is no longer over the icon.
Private Sub TrackMouse()
  Dim X As Long
  Dim Y As Long
  Call CursorOverIcon(m_hWndParent, m_TrayID, X, Y)
  m_NotifyX = X
  m_NotifyY = Y
  m_Misses = 0
  If Not m_Tracking Then
    m_HoverRaised = False
    m_RestX = X
    m_RestY = Y
    m_RestSince = GetTickCount
    m_Tracking = StartHoverTimer(m_TrayID)
  End If
End Sub

Friend Sub HoverTick()
  Dim X As Long
  Dim Y As Long
  Dim Over As Long
  If Not m_Tracking Then Exit Sub
  Over = CursorOverIcon(m_hWndParent, m_TrayID, X, Y)
  If Over = -1 Then
    ' Windows can't tell where the icon is (before Windows 7). The mouse is taken to be over
    ' the icon while the cursor is where the tray last reported it. Moves over the icon are
    ' reported, so a cursor that is somewhere else at two checks in a row has left the icon.
    If (X = m_NotifyX And Y = m_NotifyY) Then
      m_Misses = 0
    Else
      m_Misses = (m_Misses + 1)
    End If
    If m_Misses < 2 Then Over = 1 Else Over = 0
  End If
  If Over = 0 Then
    StopTracking
    RaiseEvent MouseLeave
    Exit Sub
  End If
  If Not (X = m_RestX And Y = m_RestY) Then
    m_RestX = X
    m_RestY = Y
    m_RestSince = GetTickCount
  ElseIf Not m_HoverRaised Then
    If (GetTickCount - m_RestSince) >= GetHoverTime Then
      m_HoverRaised = True
      RaiseEvent MouseHover
    End If
  End If
End Sub

Private Sub StopTracking()
  If m_Tracking Then
    StopHoverTimer m_TrayID
    m_Tracking = False
  End If
End Sub

Private Sub SetIcon(New_Icon As IPictureDisp)
  If Not m_Icon Is New_Icon Then
    Set m_Icon = New_Icon
    If m_InTray Then
      If m_Icon Is Nothing Then
        RemoveFromTray
      Else
        ChangeTrayIcon
      End If
    End If
  End If
End Sub

' Adds the icon. Returns True if it is in the tray; on failure nothing is left subclassed.
Private Function PutInTray() As Boolean
  If m_hWndParent = 0 Then Exit Function
  If m_Icon Is Nothing Then Exit Function
  If Not SubclassTrayWindow(m_hWndParent) Then Exit Function
  If AddIcon Then
    PutInTray = True
  Else
    UnsubclassTrayWindow m_hWndParent
  End If
End Function

' Explorer has restarted and the tray is empty: add the icon again.
' If that fails, the icon is no longer in the tray (InTray becomes False).
Friend Sub TaskbarCreated()
  If m_InTray Then
    StopTracking
    If Not AddIcon Then
      UnsubclassTrayWindow m_hWndParent
      m_InTray = False
    End If
  End If
End Sub

' Sends NIM_ADD with the icon, tip and callback message.
Private Function AddIcon() As Boolean
  With niData
    .cbSize = GetSysTraySize
    .hWnd = m_hWndParent
    .uID = m_TrayID
    .uFlags = NIF_ICON Or NIF_MESSAGE
    If Not m_Tip = "" Then
      .uFlags = .uFlags Or NIF_TIP
      .szTip = FixedText(m_Tip, Len(.szTip))
    End If
    .uCallbackMessage = WM_MYHOOK
    .hIcon = m_Icon
  End With
  AddIcon = Not (Shell_NotifyIcon(NIM_ADD, niData) = 0)
End Function

Private Sub RemoveFromTray()
  StopTracking
  If m_InTray Then
    With niData
      .hWnd = m_hWndParent
      .uID = m_TrayID
      .uFlags = 0
    End With
    Shell_NotifyIcon NIM_DELETE, niData
    UnsubclassTrayWindow m_hWndParent
    m_InTray = False
  End If
End Sub

Private Sub ChangeTrayIcon()
  If m_InTray Then
    With niData
      .uFlags = NIF_ICON
      .hIcon = m_Icon
    End With
    Shell_NotifyIcon NIM_MODIFY, niData
  End If
End Sub

Private Sub ChangeTrayTip()
  If m_InTray Then
    With niData
      .uFlags = NIF_TIP
      .szTip = FixedText(m_Tip, Len(.szTip))
    End With
    Shell_NotifyIcon NIM_MODIFY, niData
  End If
End Sub

' Text for a fixed-length string field: cut to fit and always ended by a null character.
' Without the null, Windows reads the space padding as part of the text.
Private Function FixedText(Text As String, FieldLength As Long) As String
  FixedText = (Left$(Text, (FieldLength - 1)) & vbNullChar)
End Function

Private Sub Class_Initialize()
  m_TrayID = AddTrayClass(ObjPtr(Me))
End Sub

Private Sub Class_Terminate()
  RemoveFromTray
  RemoveTrayClass m_TrayID
End Sub
