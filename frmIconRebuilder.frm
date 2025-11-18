VERSION 5.00
Begin VB.Form frmIconRebuilder 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4320
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   7455
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   7455
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frmBack 
      Height          =   1905
      Left            =   180
      TabIndex        =   0
      Top             =   270
      Width           =   6840
      Begin VB.Label lblRebuild 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rebuilding Icon Cache - Please wait..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   360
         TabIndex        =   1
         Top             =   360
         Width           =   6660
      End
   End
End
Attribute VB_Name = "frmIconRebuilder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Friend Sub SetForm()
  Me.Show
  WindowOnTop Me.hWnd, True
  frmBack.Move 60, 60
  lblRebuild.Move 60, 210
  frmBack.Width = (lblRebuild.Width + 120)
  frmBack.Height = (lblRebuild.Height + 270)
  Me.Width = ((Me.Width - Me.ScaleWidth) + (frmBack.Width + (frmBack.Left * 2)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (frmBack.Height + (frmBack.Top * 2)))
  Me.Move (Screen.Width - Me.Width) \ 2, (Screen.Height - Me.Height) \ 2
  DoEvents
End Sub

Private Sub Form_Unload(Cancel As Integer)
  WindowOnTop Me.hWnd, False
End Sub
