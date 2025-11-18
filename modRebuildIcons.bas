Attribute VB_Name = "modRebuildIcons"
Option Explicit

Public Const KEY_QUERY_VALUE As Long = &H1
Public Const KEY_SET_VALUE As Long = &H2
Public Const KEY_ALL_ACCESS As Long = &H3F
Public Const KEY_CREATE_SUB_KEY  As Long = &H4
Public Const KEY_ENUMERATE_SUB_KEYS As Long = &H8
Public Const KEY_NOTIFY As Long = &H10
Public Const KEY_CREATE_LINK As Long = &H20
Public Const READ_CONTROL As Long = &H20000
Public Const WRITE_DAC As Long = &H40000
Public Const WRITE_OWNER As Long = &H80000
Public Const SYNCHRONIZE As Long = &H100000
Public Const STANDARD_RIGHTS_REQUIRED As Long = &HF0000
Public Const STANDARD_RIGHTS_READ As Long = READ_CONTROL
Public Const STANDARD_RIGHTS_WRITE As Long = READ_CONTROL
Public Const STANDARD_RIGHTS_EXECUTE As Long = READ_CONTROL
Public Const KEY_READ As Long = STANDARD_RIGHTS_READ Or KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY
Public Const KEY_WRITE As Long = STANDARD_RIGHTS_WRITE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY
Public Const KEY_EXECUTE As Long = KEY_READ

Public Const HKEY_CLASSES_ROOT As Long = &H80000000
Public Const HKEY_CURRENT_USER As Long = &H80000001
Public Const HKEY_LOCAL_MACHINE As Long = &H80000002
Public Const HKEY_USERS As Long = &H80000003

Public Const REG_NONE As Long = &H0
Public Const REG_SZ As Long = &H1
Public Const REG_EXPAND_SZ As Long = &H2
Public Const REG_BINARY As Long = &H3
Public Const REG_DWORD As Long = &H4
Public Const REG_DWORD_LITTLE_ENDIAN As Long = &H4
Public Const REG_DWORD_BIG_ENDIAN As Long = &H5
Public Const REG_LINK As Long = &H6
Public Const REG_MULTI_SZ As Long = &H7
Public Const REG_RESOURCE_LIST As Long = &H8
Public Const REG_FULL_RESOURCE_DESCRIPTOR As Long = &H9
Public Const REG_RESOURCE_REQUIREMENTS_LIST As Long = &HA

Public Const ERROR_SUCCESS As Long = 0
Public Const ERROR_BADDB As Long = 1009
Public Const ERROR_BADKEY As Long = 1010
Public Const ERROR_CANTOPEN As Long = 1011
Public Const ERROR_CANTREAD As Long = 1012
Public Const ERROR_CANTWRITE As Long = 1013
Public Const ERROR_OUTOFMEMORY As Long = 14
Public Const ERROR_INVALID_PARAMETER As Long = 87
Public Const ERROR_ACCESS_DENIED As Long = 5
Public Const ERROR_MORE_DATA As Long = 234
Public Const ERROR_NO_MORE_ITEMS As Long = 259

Public Const HWND_BROADCAST As Long = &HFFFF&
Public Const WM_SETTINGCHANGE As Long = &H1A
Public Const SPI_SETNONCLIENTMETRICS As Long = &H2A
Public Const SMTO_ABORTIFHUNG As Long = &H2

Public Type SECURITY_ATTRIBUTES
  nLength As Long
  lpSecurityDescriptor As Long
  bInheritHandle As Long
End Type

Public Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Public Declare Function RegSetValueExString Lib "advapi32" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByVal lpValue As String, ByVal cbData As Long) As Long
Public Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long
Public Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpszValueName As String, ByVal lpdwRes As Long, lpType As Long, lpData As Any, nSize As Long) As Long

Public Declare Function SendMessageTimeout Lib "user32" Alias "SendMessageTimeoutA" (ByVal hWnd As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal fuFlags As Long, ByVal uTimeout As Long, lpdwResult As Long) As Long

Public Declare Function LockWindowUpdate Lib "user32" (ByVal hwndLock As Long) As Long

Public Declare Function GetDesktopWindow Lib "user32" () As Long

Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Public Declare Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long

Public Sub RebuildIcons()
  Dim hKey As Long
  Dim dwKeyType As Long
  Dim dwDataType As Long
  Dim dwDataSize As Long
  Dim sKeyName As String
  Dim sValue As String
  Dim sData As String
  Dim sDataRet As String
  Dim tmp As Long
  Dim sNewValue As String
  Dim dwNewValue As Long
  Dim Success As Long
  Load frmIconRebuilder
  frmIconRebuilder.SetForm
  dwKeyType = HKEY_CURRENT_USER
  sKeyName = "Control Panel\Desktop\WindowMetrics"
  sValue = "Shell Icon Size"
  hKey = RegKeyOpen(HKEY_CURRENT_USER, sKeyName)
  If Not hKey = 0 Then
    'Debug.Print "RegKeyOpen: "; hKey
    dwDataSize = RegGetStringSize(ByVal hKey, sValue, dwDataType)
    'Debug.Print "RegGetStringSize: "; dwDataSize
    If dwDataSize > 0 Then
      sDataRet = RegGetStringValue(hKey, sValue, dwDataSize)
      If Not sDataRet = "" Then
        'Debug.Print "RegGetStringValue: "; sDataRet
        tmp = CLng(sDataRet)
        tmp = (tmp - 1)
        sNewValue = CStr(tmp) & Chr(0)
        dwNewValue = Len(sNewValue)
        If RegWriteStringValue(hKey, sValue, dwDataType, sNewValue) = ERROR_SUCCESS Then
          SendMessageTimeout HWND_BROADCAST, WM_SETTINGCHANGE, SPI_SETNONCLIENTMETRICS, 0&, SMTO_ABORTIFHUNG, 10000&, Success
          sDataRet = sDataRet & Chr(0)
          RegWriteStringValue hKey, sValue, dwDataType, sDataRet
          SendMessageTimeout HWND_BROADCAST, WM_SETTINGCHANGE, SPI_SETNONCLIENTMETRICS, 0&, SMTO_ABORTIFHUNG, 10000&, Success
        End If
      End If
    End If
  End If
  RegCloseKey hKey
  Unload frmIconRebuilder
  Set frmIconRebuilder = Nothing
End Sub

Private Function RegGetStringSize(ByVal hKey As Long, ByVal sValue As String, dwDataType As Long) As Long
  Dim Success As Long
  Dim dwDataSize As Long
  Success = RegQueryValueEx(hKey, sValue, 0&, dwDataType, ByVal 0&, dwDataSize)
  If Success = ERROR_SUCCESS Then
    If dwDataType = REG_SZ Then
      RegGetStringSize = dwDataSize
    End If
  End If
End Function

Private Function RegKeyOpen(dwKeyType As Long, sKeyPath As String) As Long
  Dim hKey As Long
  Dim dwOptions As Long
  Dim sAttr As SECURITY_ATTRIBUTES
  sAttr.nLength = Len(sAttr)
  sAttr.bInheritHandle = False
  dwOptions = 0&
  If RegOpenKeyEx(dwKeyType, sKeyPath, dwOptions, KEY_ALL_ACCESS, hKey) = ERROR_SUCCESS Then
    RegKeyOpen = hKey
  End If
End Function

Private Function RegGetStringValue(ByVal hKey As Long, ByVal sValue As String, dwDataSize As Long) As String
  Dim sDataRet As String
  Dim dwDataRet As Long
  Dim Success As Long
  Dim Pos As Long
  sDataRet = Space(dwDataSize)
  dwDataRet = Len(sDataRet)
  Success = RegQueryValueEx(hKey, sValue, ByVal 0&, dwDataSize, ByVal sDataRet, dwDataRet)
  If Success = ERROR_SUCCESS Then
    If dwDataRet > 0 Then
      Pos = InStr(sDataRet, Chr(0))
      RegGetStringValue = Left(sDataRet, (Pos - 1))
    End If
  End If
End Function

Private Function RegWriteStringValue(ByVal hKey, ByVal sValue, ByVal dwDataType, sNewValue) As Long
  Dim Success As Long
  Dim dwNewValue As Long
  dwNewValue = Len(sNewValue)
  If dwNewValue > 0 Then
    RegWriteStringValue = RegSetValueExString(hKey, sValue, 0&, dwDataType, sNewValue, dwNewValue)
  End If
End Function
