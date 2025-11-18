Attribute VB_Name = "modSystem"
Option Explicit

Private Const HWND_NOTOPMOST = -2
Private Const HWND_TOPMOST = -1
Private Const SWP_NOMOVE = &H2
Private Const SWP_NOSIZE = &H1
Private Const SWP_SETWINDOWPOS = SWP_NOSIZE Or SWP_NOMOVE

Public Type POINTAPI
  x As Long
  y As Long
End Type

Private Declare Function SetWindowPos Lib "user32.dll" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cX As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long

Private Declare Function IsPwrSuspendAllowed Lib "powrprof.dll" () As Long
Private Declare Function IsPwrHibernateAllowed Lib "powrprof.dll" () As Long

Public Function CanStandBy() As Boolean
  CanStandBy = CBool(IsPwrSuspendAllowed)
End Function

Public Function CanHibernate() As Boolean
  CanHibernate = CBool(IsPwrHibernateAllowed)
End Function

Public Function GetMousePosition() As POINTAPI
  GetCursorPos GetMousePosition
End Function

Public Sub WindowOnTop(hWnd As Long, OnTop As Boolean)
  Dim wFlags As Long
  If OnTop Then
    wFlags = HWND_TOPMOST
  Else
    wFlags = HWND_NOTOPMOST
  End If
  SetWindowPos hWnd, wFlags, 0&, 0&, 0&, 0&, SWP_SETWINDOWPOS
End Sub
