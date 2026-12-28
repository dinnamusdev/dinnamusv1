Attribute VB_Name = "APIs"

'Types Definition
Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Long
End Type

'Browse Folder Constants
Public Const BIF_RETURNONLYFSDIRS = 1
Public Const BIF_DONTGOBELOWDOMAIN = 2
Public Const MAX_PATH = 260

'Types Enum Definition
Public Enum T_KeyClasses
    HKEY_CLASSES_ROOT = &H80000000
    HKEY_CURRENT_CONFIG = &H80000005
    HKEY_CURRENT_USER = &H80000001
    HKEY_LOCAL_MACHINE = &H80000002
    HKEY_USERS = &H80000003
End Enum

Type BrowseInfo
    hWndOwner      As Long
    pIDLRoot       As Long
    pszDisplayName As Long
    lpszTitle      As Long
    ulFlags        As Long
    lpfnCallback   As Long
    lParam         As Long
    iImage         As Long
End Type


'Constants Definition
Private Const SYNCHRONIZE = &H100000
Private Const STANDARD_RIGHTS_ALL = &H1F0000
Private Const KEY_QUERY_VALUE = &H1
Private Const KEY_SET_VALUE = &H2
Private Const KEY_CREATE_LINK = &H20
Private Const KEY_CREATE_SUB_KEY = &H4
Private Const KEY_ENUMERATE_SUB_KEYS = &H8
Private Const KEY_EVENT = &H1
Private Const KEY_NOTIFY = &H10
Private Const READ_CONTROL = &H20000
Private Const STANDARD_RIGHTS_READ = (READ_CONTROL)
Private Const STANDARD_RIGHTS_WRITE = (READ_CONTROL)
Private Const KEY_ALL_ACCESS = ((STANDARD_RIGHTS_ALL Or KEY_QUERY_VALUE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY Or KEY_CREATE_LINK) And (Not SYNCHRONIZE))
Private Const KEY_READ = ((STANDARD_RIGHTS_READ Or KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY) And (Not SYNCHRONIZE))
Private Const KEY_EXECUTE = (KEY_READ)
Private Const KEY_WRITE = ((STANDARD_RIGHTS_WRITE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY) And (Not SYNCHRONIZE))
Private Const REG_BINARY = 3
Private Const REG_CREATED_NEW_KEY = &H1
Private Const REG_DWORD = 4
Private Const REG_DWORD_BIG_ENDIAN = 5
Private Const REG_DWORD_LITTLE_ENDIAN = 4
Private Const REG_EXPAND_SZ = 2
Private Const REG_FULL_RESOURCE_DESCRIPTOR = 9
Private Const REG_LINK = 6
Private Const REG_MULTI_SZ = 7
Private Const REG_NONE = 0
Private Const REG_SZ = 1
Private Const REG_NOTIFY_CHANGE_ATTRIBUTES = &H2
Private Const REG_NOTIFY_CHANGE_LAST_SET = &H4
Private Const REG_NOTIFY_CHANGE_NAME = &H1
Private Const REG_NOTIFY_CHANGE_SECURITY = &H8
Private Const REG_OPTION_BACKUP_RESTORE = 4
Private Const REG_OPTION_CREATE_LINK = 2
Private Const REG_OPTION_NON_VOLATILE = 0
Private Const REG_OPTION_RESERVED = 0
Private Const REG_OPTION_VOLATILE = 1
Private Const REG_LEGAL_CHANGE_FILTER = (REG_NOTIFY_CHANGE_NAME Or REG_NOTIFY_CHANGE_ATTRIBUTES Or REG_NOTIFY_CHANGE_LAST_SET Or REG_NOTIFY_CHANGE_SECURITY)
Private Const REG_LEGAL_OPTION = (REG_OPTION_RESERVED Or REG_OPTION_NON_VOLATILE Or REG_OPTION_VOLATILE Or REG_OPTION_CREATE_LINK Or REG_OPTION_BACKUP_RESTORE)

Public Type SHNAMEMAPPING
pszOldPath As String
pszNewPath As String
cchOldPath As Long
cchNewPath As Long
End Type

' Structure required by StartDocPrinter
'
Private Type DOC_INFO_1
   pDocName As String
   pOutputFile As String
   pDatatype As String
End Type


Type OPENFILENAME
    lStructSize As Long
    hWndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Public Type OSVERSIONINFO
        dwOSVersionInfoSize As Long
        dwMajorVersion As Long
        dwMinorVersion As Long
        dwBuildNumber As Long
        dwPlatformId As Long
        szCSDVersion As String * 128
End Type

Private Type FILETIME
   dwLowDateTime As Long
   dwHighDateTime As Long
End Type

Private Type WIN32_FIND_DATA
   dwFileAttributes As Long
   ftCreationTime As FILETIME
   ftLastAccessTime As FILETIME
   ftLastWriteTime As FILETIME
   nFileSizeHigh As Long
   nFileSizeLow As Long
   dwReserved0 As Long
   dwReserved1 As Long
   cFileName As String * MAX_PATH
   cAlternate As String * 14
End Type

Private Const INVALID_HANDLE_VALUE = -1

Private m_FreeSpace As Variant

Private m_Enhanced As Boolean

Private Const ERROR_SUCCESS = 0&

Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long

Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFilename As String, lpFindFileData As WIN32_FIND_DATA) As Long

Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long

Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long

Private Declare Function GetDiskFreeSpaceEx Lib "kernel32" Alias "GetDiskFreeSpaceExA" (ByVal lpRootPathName As String, lpFreeBytesAvailableToCaller As Currency, lpTotalNumberOfBytes As Currency, lpTotalNumberOfFreeBytes As Currency) As Long
    
Private Declare Function GetDiskFreeSpace Lib "kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpRootPathName As String, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long

Private Declare Function GetProfileString Lib "kernel32" Alias "GetProfileStringA" (ByVal lpAppName As String, ByVal lpkeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long) As Long

Private Declare Function OpenPrinter Lib "winspool.drv" Alias "OpenPrinterA" (ByVal pPrinterName As String, phPrn As Long, pDefault As Any) As Long

Private Declare Function StartDocPrinter Lib "winspool.drv" Alias "StartDocPrinterA" (ByVal hPrn As Long, ByVal Level As Long, pDocInfo As DOC_INFO_1) As Long

Private Declare Function StartPagePrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function WritePrinter Lib "winspool.drv" (ByVal hPrn As Long, pBuf As Any, ByVal cdBuf As Long, pcWritten As Long) As Long

Private Declare Function EndPagePrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function EndDocPrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function ClosePrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long

Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, ByVal lpData As String, ByRef lpcbData As Long) As Long

Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByVal lpData As String, ByVal cbData As Long) As Long

Private Declare Function RegDeleteValue Lib "advapi32.dll" Alias "RegDeleteValueA" (ByVal hKey As Long, ByVal lpValueName As String) As Long

Private Declare Function RegCreateKeyEx Lib "advapi32.dll" Alias "RegCreateKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal Reserved As Long, ByVal lpClass As String, ByVal dwOptions As Long, ByVal samDesired As Long, lpSecurityAttributes As SECURITY_ATTRIBUTES, phkResult As Long, lpdwDisposition As Long) As Long

Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long

Public Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Public Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

Declare Function GetDriveType Lib "kernel32.dll" Alias "GetDriveTypeA" (ByVal nDrive As String) As Long

Public Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As OSVERSIONINFO) As Long

Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Declare Function GetLogicalDriveStrings Lib "kernel32" Alias "GetLogicalDriveStringsA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Declare Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoA" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String, ByVal cchData As Long) As Long

Declare Function SetLocaleInfo Lib "kernel32" Alias "SetLocaleInfoA" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String) As Boolean

Declare Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long

Declare Function GetUserDefaultLCID% Lib "kernel32" ()

Public Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal LpAplicationName As String, ByVal lpkeyName As Any, ByVal lpDefault As String, ByVal lpReturnString As String, ByVal nSize As Long, ByVal lpFilename As String) As Long

Public Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Public Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long

Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long

Public Declare Sub SHFreeNameMappings Lib "shell32.dll" (ByVal hNameMappings As Long)

Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)

Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long


Public Sub Copia_de_Arquivo(vDestino As String, vOrigem As String, vHwnd As String)
On Error GoTo Erro
Dim fileop As New CSHFileOp

    fileop.ParentWnd = vHwnd
    fileop.ClearSourceFiles
    fileop.AddSourceFile vOrigem
    fileop.ClearDestFiles
    fileop.AddDestFile vDestino
    'Copy the files
    If Not fileop.CopyFiles Then
        MsgBox "Erro ao copiar arquivos."
        Exit Sub
    End If

Exit Sub
Erro:
MsgBox Err.Description
End Sub

Public Function Exclusao_de_Arquivo(vArquivo As String, vHwnd As String) As Boolean
On Error GoTo Erro
Dim fileop As New CSHFileOp
    
    fileop.ParentWnd = vHwnd
    fileop.ClearSourceFiles
    fileop.ClearDestFiles
    fileop.AddSourceFile vArquivo
    
    If Not fileop.DeleteFiles Then
        Exclusao_de_Arquivo = False
        Exit Function
    End If
    Exclusao_de_Arquivo = True

Exit Function
Erro:
MsgBox Err.Description
Exclusao_de_Arquivo = False
End Function

Public Function BuscaDiretorioCPU(vHwnd As String) As String
Dim lpIDList As Long
Dim Path$, Title$
Dim tBrowseInfo As BrowseInfo
    Title = "Selecione a pasta desejada."
    With tBrowseInfo
        .hWndOwner = vHwnd
        .lpszTitle = lstrcat(Title, "")
        .ulFlags = BIF_RETURNONLYFSDIRS + BIF_DONTGOBELOWDOMAIN
    End With
    lpIDList = SHBrowseForFolder(tBrowseInfo)
    If (lpIDList) Then
        Path = Space(MAX_PATH)
        SHGetPathFromIDList lpIDList, Path
        Path = Left(Path, InStr(Path, vbNullChar) - 1)
        BuscaDiretorioCPU = Path
    End If
End Function

Public Function Tamanho_Arquivo(vArquivo As String) As String
On Error GoTo Erro
Dim hSearch As Long
Dim wfd As WIN32_FIND_DATA

    hSearch = FindFirstFile(vArquivo, wfd)
    If hSearch <> INVALID_HANDLE_VALUE Then
        m_FileSize = wfd.nFileSizeLow
    End If
    
    Tamanho_Arquivo = FormatFileSize(m_FileSize)
    
Exit Function
Erro:
MsgBox Err.Description
End Function

Public Function Espaco_Livre(vDriver As String) As String
On Error GoTo Erro

    ' check if enhanced function is available.
    ' only true if 95/OSR2 or NT4 or higher.
    m_Enhanced = Exported("kernel32", "GetDiskFreeSpaceExA")
    
    m_FreeSpace = CDec(0)
    If m_Enhanced Then
       Dim cAvail As Currency
       Dim cTotal As Currency
       Dim cFree As Currency
       If GetDiskFreeSpaceEx(vDriver, cAvail, cTotal, cFree) Then
          m_FreeSpace = CDec(cFree * 10000)
       End If
    Else
       Dim nSecPerClus As Long
       Dim nBytPerSec As Long
       Dim nFreeClus As Long
       Dim nTotalClus As Long
       If GetDiskFreeSpace(vDriver, nSecPerClus, nBytPerSec, nFreeClus, nTotalClus) Then
          m_FreeSpace = CDec(nSecPerClus * nBytPerSec * nFreeClus)
       End If
    End If
    Espaco_Livre = FormatSize(m_FreeSpace, True)
    
Exit Function
Erro:
MsgBox Err.Description
End Function

Private Function Exported(ByVal ModuleName As String, ByVal ProcName As String) As Boolean
   Dim hModule As Long
   Dim lpProc As Long
   Dim FreeLib As Boolean
   
   ' check first to see if the module is already
   ' mapped into this process.
   hModule = GetModuleHandle(ModuleName)
   If hModule = 0 Then
      ' need to load module into this process.
      hModule = LoadLibrary(ModuleName)
      FreeLib = True
   End If
   
   ' if the module is mapped, check procedure
   ' address to verify it's exported.
   If hModule Then
      lpProc = GetProcAddress(hModule, ProcName)
      Exported = (lpProc <> 0)
   End If
   
   ' unload library if we loaded it here.
   If FreeLib Then Call FreeLibrary(hModule)
End Function

Public Function FormatSize(ByVal Size As Variant, Optional ByVal LongDisplay As Boolean = False) As String
   Dim sRet As String
   Dim nSize As Currency
   Const KB& = 1024
   Const MB& = KB * KB
   Const GB@ = MB * KB
   Const TB@ = GB * KB
   
   ' Return size of file in kilobytes.
   If Size < KB Then
      sRet = Format(Size, "#,##0") & " byte"
      If Size <> 1 Then sRet = sRet & "s"
   Else
      ' Divide to obtain base number.
      If Size >= TB Then
         nSize = Size / TB
         sRet = " TB"
      ElseIf Size >= GB Then
         nSize = Size / GB
         sRet = " GB"
      ElseIf Size >= MB Then
         nSize = Size / MB
         sRet = " MB"
      Else
         nSize = Size / KB
         sRet = " KB"
      End If
      ' Display with suitable number of decimals.
      If nSize >= 100 Then
         sRet = Format(nSize, "0") & sRet
      ElseIf nSize >= 10 Then
         sRet = Format(nSize, "0.0") & sRet
      Else
         sRet = Format(nSize, "0.00") & sRet
      End If
   End If
      
   ' Return more detailed string on request.
   If LongDisplay Then
      If Size >= KB Then
         sRet = sRet & " (" & Format(Size, "#,##0") & " bytes)"
      End If
   End If
   FormatSize = sRet
End Function

Public Function FormatFileSize(ByVal Size As Long) As String
   Dim sRet As String
   Const KB& = 1024
   Const MB& = KB * KB
   ' Return size of file in kilobytes.
   If Size < KB Then
      sRet = Format(Size, "#,##0") & " bytes"
   Else
      Select Case Size \ KB
         Case Is < 10
            sRet = Format(Size / KB, "0.00") & "KB"
         Case Is < 100
            sRet = Format(Size / KB, "0.0") & "KB"
         Case Is < 1000
            sRet = Format(Size / KB, "0") & "KB"
         Case Is < 10000
            sRet = Format(Size / MB, "0.00") & "MB"
         Case Is < 100000
            sRet = Format(Size / MB, "0.0") & "MB"
         Case Is < 1000000
            sRet = Format(Size / MB, "0") & "MB"
         Case Is < 10000000
            sRet = Format(Size / MB / KB, "0.00") & "GB"
      End Select
      sRet = sRet & " (" & Format(Size, "#,##0") & " bytes)"
   End If
   FormatFileSize = sRet
End Function

Public Function cGetSystemDirectory() As String
On Error GoTo Erro
Dim Success&, WinSysDir$
    
    WinSysDir = Space(144)
    Success = GetSystemDirectory(WinSysDir, 144)
    
    WinSysDir = Left(Trim(WinSysDir), Len(Trim(WinSysDir)) - 1)
    cGetSystemDirectory = WinSysDir

Exit Function
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS"
Resume Next
End Function

Public Function cGetTempPath() As String
Dim Success&, TempDir$
    TempDir = Space(255)
    Success = GetTempPath(255, TempDir)
    
    cGetTempPath = Trim(TempDir)
    
End Function

Public Function IsFile(SpecIn As String) As Boolean
   Dim Attr As Byte
   '
   ' Guard against bad SpecIn by ignoring errors.
   '
   On Error Resume Next
   '
   ' Get attribute of SpecIn.
   '
   Attr = GetAttr(SpecIn)
   If Err = 0 Then
      '
      ' No error, so something was found.
      ' If Directory attribute set, then not a file.
      '
      If (Attr And vbDirectory) = vbDirectory Then
         IsFile = False
      Else
         IsFile = True
      End If
   End If
End Function

Public Sub SpoolFile(sFile As String, PrnName As String, Optional AppName As String = "")
   Dim hPrn As Long
   Dim Buffer() As Byte
   Dim hFile As Integer
   Dim Written As Long
   Dim di As DOC_INFO_1
   Dim i As Long
   Const BufSize As Long = &H4000
   '
   ' Extract filename from passed spec, and build job name.
   ' Fill remainder of DOC_INFO_1 structure.
   '
   If InStr(sFile, "\") Then
      For i = Len(sFile) To 1 Step -1
         If Mid(sFile, i, 1) = "\" Then Exit For
         di.pDocName = Mid(sFile, i, 1) & di.pDocName
      Next i
   Else
      di.pDocName = sFile
   End If
   If Len(AppName) Then
      di.pDocName = AppName & ": " & di.pDocName
   End If
   di.pOutputFile = vbNullString
   di.pDatatype = "RAW"
   '
   ' Open printer for output to obtain handle.
   ' Set it up to begin recieving raw data.
   '
   Call OpenPrinter(PrnName, hPrn, ByVal 0&)
   Call StartDocPrinter(hPrn, 1, di)
   Call StartPagePrinter(hPrn)
   '
   ' Open file and pump it to the printer.
   '
   hFile = FreeFile
   Open sFile For Binary Access Read As hFile
      '
      ' Read in 16K buffers and spool.
      '
      ReDim Buffer(1 To BufSize) As Byte
      For i = 1 To LOF(hFile) \ BufSize
         Get #hFile, , Buffer
         Call WritePrinter(hPrn, Buffer(1), BufSize, Written)
      Next i
      '
      ' Get last chunk of file if it doesn't
      ' fit evenly into a 16K buffer.
      '
      If LOF(hFile) Mod BufSize Then
         ReDim Buffer(1 To (LOF(hFile) Mod BufSize)) As Byte
         Get #hFile, , Buffer
         Call WritePrinter(hPrn, Buffer(1), UBound(Buffer), Written)
      End If
   Close #hFile
   '
   ' Shut down spooling process.
   '
   Call EndPagePrinter(hPrn)
   Call EndDocPrinter(hPrn)
   Call ClosePrinter(hPrn)
End Sub


Public Function cGetOpenFileName(vForm As Form) As String
'The code to call the Open Dialog box is in the
'fGetOpenFileName function
Dim Path$, Filter$
    Filter = "All Files (*.MDF;*.LDF)" & Chr(0)
    Path = fGetOpenFileName(Filter, vForm, "DinnamuS - Localização do Banco de Dados", CurDir, "*.*")
    Path = Replace(Path, vbCrLf, "")
    Path = Replace(Path, vbCr, "")
    Path = Replace(Path, vbLf, "")
    i = 1
    While Asc(Mid(Path, i, 1)) <> 0
        i = i + 1
    Wend
    Path = Left(Path, i - 1)
    i = Len(Path)
    While Mid(Path, i, 1) <> "\"
        i = i - 1
    Wend
    Path = Left(Path, i - 1)
    If Path <> "Cancel" Then
        cGetOpenFileName = CStr(Path)
    End If
End Function

Public Function BuscaArquivo(vForm As Form, vExtenção As String, vLocal As String, vMensagem As String, vExtencaoInicial As String) As String
'The code to call the Open Dialog box is in the
'fGetOpenFileName function
Dim Path$, Filter$
    Filter = "Arquivos de Backup (" & vExtenção & ")" & Chr(0)
    Path = fGetOpenFileName(Filter, vForm, vMensagem, vLocal, vExtencaoInicial)
    Path = Replace(Path, vbCrLf, "")
    Path = Replace(Path, vbCr, "")
    Path = Replace(Path, vbLf, "")
    i = 1
    If Path <> "Cancel" Then
        While Asc(Mid(Path, i, 1)) <> 0
            i = i + 1
        Wend
        Path = Left(Path, i - 1)
        i = Len(Path)
        BuscaArquivo = CStr(Path)
    End If
End Function

Public Function fGetOpenFileName(Filter As String, vvForm As Form, vTitulo As String, vDiretorioInicial As String, vExtInicial As String)
'I have made this into a function so that I can use
'it from other functions.
Dim OpenFile As OPENFILENAME, Temp$
Dim Success As Long, FileTitleLength%
    OpenFile.lpstrInitialDir = vDiretorioInicial
    OpenFile.lStructSize = Len(OpenFile)
    OpenFile.hWndOwner = vvForm.hwnd
    OpenFile.hInstance = App.hInstance
    OpenFile.lpstrFilter = Filter
    OpenFile.nFilterIndex = 1
    OpenFile.lpstrFile = vExtInicial & String(257 - Len(Trim(vExtInicial)), 0)
    OpenFile.nMaxFile = Len(OpenFile.lpstrFile) - 1
    OpenFile.lpstrFileTitle = OpenFile.lpstrFile
    OpenFile.nMaxFileTitle = OpenFile.nMaxFile
    OpenFile.lpstrTitle = vTitulo
    OpenFile.flags = 0
    Success = GetOpenFileName(OpenFile)
    If Success = 0 Then
        fGetOpenFileName = "Cancel"
    Else:
'The next two lines remove null length strings.
'Trim does not work. Anyone got a better idea?
        fGetOpenFileName = Trim(OpenFile.lpstrFile)
    End If
End Function


Public Function VerificarSistemaOperacional() As String
On Error GoTo Erro
    Dim OSInfo As OSVERSIONINFO, PId As String
    OSInfo.dwOSVersionInfoSize = Len(OSInfo)
    ret& = GetVersionEx(OSInfo)
    
    If ret& = 0 Then MsgBox "Error Getting Version Information": Exit Function
        Select Case OSInfo.dwPlatformId
            Case 0
                PId = "Windows 32s"
            Case 1
                PId = "Windows 95/98"
            Case 2
                PId = "Windows 2000/XP"
        End Select
    
    VerificarSistemaOperacional = PId
Exit Function
Erro:
MsgBox Err.Description, vbCritical, "Instalação DinnamuS"
End Function

Public Function VerificarDiretorioWindows() As String
On Error GoTo Erro
            
    Dim vDirWin As String
    Dim vRetorno As Long
    vDirWin = String(255, Chr$(0))
    vRetorno = APIs.GetWindowsDirectory(vDirWin, 255)
    vDirWin = Left$(vDirWin, InStr(1, vDirWin, Chr$(0)) - 1)
    If Len(vDirWin) > 3 Then
        vDirWin = vDirWin & "\"
    End If
    VerificarDiretorioWindows = vDirWin
    
Exit Function
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS"
End Function

Public Function LocalizaJanela(vJanela As String) As Boolean
On Error GoTo Erro
Dim winHwnd As Long
Dim RetVal As Long

winHwnd = FindWindow(vbNullString, vJanela)

Debug.Print winHwnd

If winHwnd <> 0 Then
   MsgBox "Para realizar esta ação, deve-se fechar a tela " & vJanela & ".", vbExclamation, "DinnamuS"
   LocalizaJanela = True
Else
   LocalizaJanela = False
End If

Exit Function
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS"
LocalizaJanela = True
End Function
 
Public Function cGetComputerName() As String
On Error GoTo Erro
Dim PCName$, Success&
    
    PCName = Space(100)
    Success = GetComputerName(PCName, 100)
    cGetComputerName = Trim(PCName)

Exit Function
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS"
End Function

Public Function cGetLogicalDriveStrings() As String
Dim Success&, D$, X&, Y&, Z&
Dim DriveLetters As String * 256
Dim msg As String
    DriveLetters = 255
    Success = GetLogicalDriveStrings(255, DriveLetters)
On Error GoTo ErrorHandler
    Do
        X = Y + 1
        Z = Z + 1
        Y = InStr(X, DriveLetters, "\")
        If Y > 0 Then
            D = Mid$(DriveLetters, Y - 2, 3)
        Else
            cGetLogicalDriveStrings = msg
            Exit Function
        End If
        msg = msg & D & " ,"
    Loop Until Y = 0
ErrorHandler:
MsgBox Err.Description, "DinnamuS"
End Function

Public Function cGetDriveType(vPath As String) As String
On Error GoTo Erro
Dim Drive$, DriveType$, X&
    Drive = UCase(Left(vPath, 3))
    X = GetDriveType(Drive)
    Select Case X
        Case 2: DriveType = "removable drive."
        Case 3: DriveType = "fixed drive."
        Case 4: DriveType = "remote drive."
        Case 5: DriveType = "CDROM drive."
        Case 6: DriveType = "ramdisk."
    End Select
    cGetDriveType = DriveType

Exit Function
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS"
End Function


Public Function LerRegistroWindows() As Variant
On Error GoTo DKJFJK


  Dim lngType As Long, varRetString As Variant
  Dim lngI As Long, intChar As Integer

    CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONECT"
  
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONECT", "Logim", "sa"
  
    varRetString = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONECT", "Logim")
  
  LerRegistroWindows = varRetString

  
    'SaveSetting "Teste", "Inicio", "Top", 75
    'i = GetSetting("Teste", "Inicio", "Left", "0")

Exit Function
DKJFJK:
End Function

'Delete e Registry Key with all his contained Values
Public Sub DeleteRegistryKey(rClass As T_KeyClasses, Path As String)
    Dim res As Long

    res = RegDeleteKey(rClass, Path)
End Sub

'Delete a Value from the Registry
Public Sub DeleteValue(rClass As T_KeyClasses, Path As String, sKey As String)
    Dim hKey As Long
    Dim res As Long

    res = RegOpenKeyEx(rClass, Path, 0, KEY_ALL_ACCESS, hKey)
    res = RegDeleteValue(hKey, sKey)
    RegCloseKey hKey
End Sub

'Creates a New Registry Key
Public Sub CreateRegistryKey(rClass As T_KeyClasses, Path As String)
    Dim hKey As Long
    Dim res As Long
    Dim Y As SECURITY_ATTRIBUTES
    Dim Operation As Long

    res = RegCreateKeyEx(rClass, Path, 0, "", 0, KEY_ALL_ACCESS, Y, hKey, Operation)
    RegCloseKey hKey
End Sub

'Get a specific Registry Value (to access the Default Registry Key Value set sKey parameter as "")
Public Function GetRegValue(KeyRoot As T_KeyClasses, Path As String, sKey As String) As String
    Dim hKey As Long
    Dim KeyValType As Long
    Dim KeyValSize As Long
    Dim KeyVal As String
    Dim tmpVal As String
    Dim res As Long
    Dim i As Integer

    res = RegOpenKeyEx(KeyRoot, Path, 0, KEY_ALL_ACCESS, hKey)
    If res <> 0 Then GoTo Errore
    tmpVal = String(1024, 0)
    KeyValSize = 1024
    res = RegQueryValueEx(hKey, sKey, 0, KeyValType, tmpVal, KeyValSize)
    If res <> 0 Then GoTo Errore
    If (Asc(Mid(tmpVal, KeyValSize, 1)) = 0) Then
        tmpVal = Left(tmpVal, KeyValSize - 1)
    Else
        tmpVal = Left(tmpVal, KeyValSize)
    End If
    Select Case KeyValType
    Case REG_SZ
        KeyVal = tmpVal
    Case REG_DWORD
        For i = Len(tmpVal) To 1 Step -1
            KeyVal = KeyVal + Hex(Asc(Mid(tmpVal, i, 1)))
        Next
        KeyVal = Format("&h" + KeyVal)
    End Select
    GetRegValue = KeyVal
    RegCloseKey hKey
    Exit Function
Errore:
    GetRegValue = ""
    RegCloseKey hKey
End Function

'Create or Modify a Registry Value (to access the Default Registry Key Value set sKey parameter as "")
Public Function SetRegValue(KeyRoot As T_KeyClasses, Path As String, sKey As String, NewValue As String) As Boolean
    Dim hKey As Long
    Dim KeyValType As Long
    Dim KeyValSize As Long
    Dim KeyVal As String
    Dim tmpVal As String
    Dim res As Long
    Dim i As Integer
    Dim X As Long

    res = RegOpenKeyEx(KeyRoot, Path, 0, KEY_ALL_ACCESS, hKey)
    If res <> 0 Then GoTo Errore
    tmpVal = String(1024, 0)
    KeyValSize = 1024
    res = RegQueryValueEx(hKey, sKey, 0, KeyValType, tmpVal, KeyValSize)
    Select Case res
    Case 2
        KeyValType = REG_SZ
    Case Is <> 0
        GoTo Errore
    End Select
    Select Case KeyValType
    Case REG_SZ
        tmpVal = NewValue
    Case REG_DWORD
        X = Val(NewValue)
        tmpVal = ""
        For i = 0 To 3
            tmpVal = tmpVal & Chr(X Mod 256)
            X = X \ 256
        Next
    End Select
    KeyValSize = Len(tmpVal)
    res = RegSetValueEx(hKey, sKey, 0, KeyValType, tmpVal, KeyValSize)
    If res <> 0 Then GoTo Errore
    SetRegValue = True
    RegCloseKey hKey
    Exit Function
Errore:
    SetRegValue = False
    RegCloseKey hKey
End Function

