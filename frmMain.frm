VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   0  'None
   ClientHeight    =   3090
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   4680
   ControlBox      =   0   'False
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuBootMenu 
      Caption         =   "BootMenu"
      Begin VB.Menu mnuLogOff 
         Caption         =   "Log Off"
      End
      Begin VB.Menu mnuReboot 
         Caption         =   "Reboot"
      End
      Begin VB.Menu mnuShutDown 
         Caption         =   "Shut Down"
      End
      Begin VB.Menu mnuStandBy 
         Caption         =   "StandBy"
      End
      Begin VB.Menu mnuHibernate 
         Caption         =   "Hibernate"
      End
      Begin VB.Menu mnuSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuForce 
         Caption         =   "Force Immediate Logout"
      End
      Begin VB.Menu mnuSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRefreshIcons 
         Caption         =   "Rebuild Windows Icon Cache"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub mnuForce_Click()
  DoForce = Not DoForce
  mnuForce.Checked = DoForce
  ShowMenu = True
End Sub

Private Sub mnuHibernate_Click()
  ExitMode = Hibernate
  DoExit = True
End Sub

Private Sub mnuLogOff_Click()
  ExitMode = LogOff
  DoExit = True
End Sub

Private Sub mnuReboot_Click()
  ExitMode = Restart
  DoExit = True
End Sub

Private Sub mnuRefreshIcons_Click()
  RebuildIcons
  ShowMenu = True
End Sub

Private Sub mnuShutDown_Click()
  ExitMode = ShutDown
  DoExit = True
End Sub

Private Sub mnuStandBy_Click()
  ExitMode = StandBy
  DoExit = True
End Sub
