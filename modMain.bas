Attribute VB_Name = "modMain"
Option Explicit

Private Type tagINITCOMMONCONTROLSEX   ' icc
   dwSize As Long   ' size of this structure
   dwICC As Long    ' flags indicating which classes to be initialized.
End Type

Public Const ICC_LISTVIEW_CLASSES As Long = &H1 'listview, header
Public Const ICC_TREEVIEW_CLASSES As Long = &H2 'treeview, tooltips
Public Const ICC_BAR_CLASSES As Long = &H4      'toolbar, statusbar, trackbar, tooltips
Public Const ICC_TAB_CLASSES As Long = &H8      'tab, tooltips
Public Const ICC_UPDOWN_CLASS As Long = &H10    'updown
Public Const ICC_PROGRESS_CLASS As Long = &H20  'progress
Public Const ICC_HOTKEY_CLASS As Long = &H40    'hotkey
Public Const ICC_ANIMATE_CLASS As Long = &H80   'animate
Public Const ICC_WIN95_CLASSES As Long = &HFF   'everything else
Public Const ICC_DATE_CLASSES As Long = &H100   'month picker, date picker, time picker, updown
Public Const ICC_USEREX_CLASSES As Long = &H200 'comboex
Public Const ICC_COOL_CLASSES As Long = &H400   'rebar (coolbar) control

Public Const ICC_INTERNET_CLASSES As Long = &H800
Public Const ICC_PAGESCROLLER_CLASS As Long = 1000 'page scroller
Public Const ICC_NATIVEFNTCTL_CLASS As Long = 2000 'native font control

Public Const ICC_STANDARD_CLASSES As Long = 4000
Public Const ICC_LINK_CLASS As Long = 8000

Private Declare Sub InitCommonControls Lib "comctl32" ()
Private Declare Function InitCommonControlsEx Lib "comctl32" _
      (lpInitCtrls As tagINITCOMMONCONTROLSEX) As Boolean

Global ExitMode As EXITWINDOWS_Constants
Global DoExit As Boolean
Global DoForce As Boolean
Global ShowMenu As Boolean

Dim MousePos As POINTAPI

Sub Main()
  InitComCtl32
  MousePos = GetMousePosition
  Load frmMain
  ShowMenu = True
  Do While ShowMenu
    ShowMenu = False
    frmMain.mnuHibernate.Visible = CanHibernate
    frmMain.PopupMenu frmMain.mnuBootMenu, , MousePos.x, MousePos.y
  Loop
  Unload frmMain
  Set frmMain = Nothing
  If DoExit Then
    ExitWindows ExitMode, DoForce
  End If
End Sub

Private Function InitComCtl32() As Boolean
   Dim icc As tagINITCOMMONCONTROLSEX
   
   On Error GoTo Err_OldVersion
  
   With icc
      .dwSize = Len(icc)
      .dwICC = ICC_WIN95_CLASSES Or ICC_LISTVIEW_CLASSES Or ICC_TREEVIEW_CLASSES
   End With
   InitComCtl32 = InitCommonControlsEx(icc)
   Exit Function
Err_OldVersion:
   InitCommonControls
End Function
