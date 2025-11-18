Attribute VB_Name = "modShutdown"
Option Explicit

Private Const EWX_LOGOFF As Long = &H0
Private Const EWX_SHUTDOWN As Long = &H1
Private Const EWX_REBOOT As Long = &H2
Private Const EWX_FORCE As Long = &H4
Private Const EWX_HIBERNATE = &H5
Private Const EWX_STANDBY = &H6
Private Const EWX_NONE = -11

Private Const VER_PLATFORM_WIN32s = 0
Private Const VER_PLATFORM_WIN32_WINDOWS = 1
Private Const VER_PLATFORM_WIN32_NT = 2

Private Const TOKEN_ADJUST_PRIVILEGES = &H20
Private Const TOKEN_QUERY = &H8
Private Const SE_PRIVILEGE_ENABLED = &H2

Public Enum EXITWINDOWS_Constants
  LogOff = &H1
  Restart = &H2
  ShutDown = &H4
  Hibernate = &H8
  StandBy = &H10
End Enum

Private Type LUID
  dwLowPart As Long
  dwHighPart As Long
End Type

Private Type LUID_AND_ATTRIBUTES
  udtLUID As LUID
  dwAttributes As Long
End Type

Private Type TOKEN_PRIVILEGES
  PrivilegeCount As Long
  laa As LUID_AND_ATTRIBUTES
End Type

Private Type SECURITY_ATTRIBUTES
  nLength As Long
  lpSecurityDescriptor As Long
  bInheritHandle As Long
End Type

Private Type OSVERSIONINFO
  OSVSize As Long
  dwVerMajor As Long
  dwVerMinor As Long
  dwBuildNumber As Long
  PlatformID As Long
  szCSDVersion As String * 128
End Type

Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As OSVERSIONINFO) As Long

Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, TokenHandle As Long) As Long

Private Declare Function LookupPrivilegeValue Lib "advapi32" Alias "LookupPrivilegeValueA" (ByVal lpSystemName As String, ByVal lpName As String, lpLuid As LUID) As Long
Private Declare Function AdjustTokenPrivileges Lib "advapi32" (ByVal TokenHandle As Long, ByVal DisableAllPrivileges As Long, NewState As TOKEN_PRIVILEGES, ByVal BufferLength As Long, PreviousState As Any, ReturnLength As Long) As Long

Private Declare Function ExitWindowsEx Lib "user32" (ByVal dwOptions As Long, ByVal dwReserved As Long) As Long
Private Declare Function SetSystemPowerState Lib "kernel32" (ByVal fSuspend As Long, ByVal fForce As Long) As Long

Public Function ExitWindows(ExitMode As EXITWINDOWS_Constants, Optional ForceFlag As Boolean = False) As Boolean
  Dim ewCode As Long
  Select Case ExitMode
    Case StandBy, Hibernate
      ewCode = 1
    Case Else
      ewCode = GetExitWindowsModeFromConstant(ExitMode)
  End Select
  If Not ewCode = EWX_NONE Then
    If PrepareForShutdown Then
      If (ExitMode = StandBy Or ExitMode = Hibernate) Then
        If ExitMode = StandBy Then
          ewCode = True
        Else
          ewCode = False
        End If
        SetSystemPowerState ewCode, ForceFlag
      Else
        If ForceFlag Then
          ewCode = (ewCode Or EWX_FORCE)
        End If
        ExitWindowsEx ewCode, 0&
      End If
      ExitWindows = True
    End If
  End If
End Function

Private Function GetExitWindowsModeFromConstant(ExitMode As EXITWINDOWS_Constants) As Long
  Select Case ExitMode
    Case EXITWINDOWS_Constants.LogOff
      GetExitWindowsModeFromConstant = EWX_LOGOFF
    Case EXITWINDOWS_Constants.Restart
      GetExitWindowsModeFromConstant = EWX_REBOOT
    Case EXITWINDOWS_Constants.ShutDown
      GetExitWindowsModeFromConstant = EWX_SHUTDOWN
    Case Else
      GetExitWindowsModeFromConstant = EWX_NONE
  End Select
End Function

Private Function PrepareForShutdown() As Boolean
  If IsWinNT Then
    PrepareForShutdown = EnableShutdownPrivileges
  Else
    PrepareForShutdown = True
  End If
End Function

Private Function IsWinNT() As Boolean
  Dim osv As OSVERSIONINFO
  osv.OSVSize = Len(osv)
  If GetVersionEx(osv) = 1 Then
    IsWinNT = ((osv.PlatformID = VER_PLATFORM_WIN32_NT) And (osv.dwVerMajor >= 4))
  End If
End Function

Private Function EnableShutdownPrivileges() As Boolean
  Dim hProcessHandle As Long
  Dim hTokenHandle As Long
  Dim lpv_la As LUID
  Dim Token As TOKEN_PRIVILEGES
  hProcessHandle = GetCurrentProcess
  If Not hProcessHandle = 0 Then
    If Not OpenProcessToken(hProcessHandle, (TOKEN_ADJUST_PRIVILEGES Or TOKEN_QUERY), hTokenHandle) = 0 Then
      If Not LookupPrivilegeValue(vbNullString, "SeShutdownPrivilege", lpv_la) = 0 Then
        With Token
          .PrivilegeCount = 1
          With .laa
            .udtLUID = lpv_la
            .dwAttributes = SE_PRIVILEGE_ENABLED
          End With
        End With
        If Not AdjustTokenPrivileges(hTokenHandle, False, Token, ByVal 0&, ByVal 0&, ByVal 0&) = 0 Then
          EnableShutdownPrivileges = True
        End If
      End If
    End If
  End If
End Function
