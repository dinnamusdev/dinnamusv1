Attribute VB_Name = "APIs"
Public clArquivosSelecionadosMod As New Collection
Private Declare Function RtlGetVersion Lib "NTDLL" (ByRef lpVersionInformation As Long) As Long
Private Type OPENFILENAME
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
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Public Enum LnFlags
    OFN_ALLOWMULTISELECT = &H200
    OFN_CREATEPROMPT = &H2000
    OFN_ENABLEHOOK = &H20
    OFN_ENABLETEMPLATE = &H40
    OFN_ENABLETEMPLATEHANDLE = &H80
    OFN_EXPLORER = &H80000
    OFN_EXTENSIONDIFFERENT = &H400
    OFN_FILEMUSTEXIST = &H1000
    OFN_HIDEREADONLY = &H4
    OFN_LONGNAMES = &H200000
    OFN_NOCHANGEDIR = &H8
    OFN_NODEREFERENCELINKS = &H100000
    OFN_NOLONGNAMES = &H40000
    OFN_NONETWORKBUTTON = &H20000
    OFN_NOREADONLYRETURN = &H8000
    OFN_NOTESTFILECREATE = &H10000
    OFN_NOVALIDATE = &H100
    OFN_OVERWRITEPROMPT = &H2
    OFN_PATHMUSTEXIST = &H800
    OFN_READONLY = &H1
    OFN_SHAREAWARE = &H4000
    OFN_SHOWHELP = &H10
End Enum




Declare Function MessageBox% Lib "User32.dll" (ByVal hWnd%, ByVal lpText$, ByVal lpCaption$, ByVal wType%)
Public cPasswordSA As String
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

Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long

Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long

Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long

Private Declare Function GetDiskFreeSpaceEx Lib "kernel32" Alias "GetDiskFreeSpaceExA" (ByVal lpRootPathName As String, lpFreeBytesAvailableToCaller As Currency, lpTotalNumberOfBytes As Currency, lpTotalNumberOfFreeBytes As Currency) As Long
    
Private Declare Function GetDiskFreeSpace Lib "kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpRootPathName As String, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long

Private Declare Function GetProfileString Lib "kernel32" Alias "GetProfileStringA" (ByVal lpAppName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long) As Long

Private Declare Function OpenPrinter Lib "winspool.drv" Alias "OpenPrinterA" (ByVal pPrinterName As String, phPrn As Long, pDefault As Any) As Long

Private Declare Function StartDocPrinter Lib "winspool.drv" Alias "StartDocPrinterA" (ByVal hPrn As Long, ByVal level As Long, pDocInfo As DOC_INFO_1) As Long

Private Declare Function StartPagePrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function WritePrinter Lib "winspool.drv" (ByVal hPrn As Long, pBuf As Any, ByVal cdBuf As Long, pcWritten As Long) As Long

Private Declare Function EndPagePrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function EndDocPrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function ClosePrinter Lib "winspool.drv" (ByVal hPrn As Long) As Long

Private Declare Function RegOpenKeyEx Lib "AdvAPI32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long

Private Declare Function RegCloseKey Lib "AdvAPI32.dll" (ByVal hKey As Long) As Long

Private Declare Function RegQueryValueEx Lib "AdvAPI32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, ByVal lpData As String, ByRef lpcbData As Long) As Long

Private Declare Function RegSetValueEx Lib "AdvAPI32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByVal lpData As String, ByVal cbData As Long) As Long

Private Declare Function RegDeleteValue Lib "AdvAPI32.dll" Alias "RegDeleteValueA" (ByVal hKey As Long, ByVal lpValueName As String) As Long

Private Declare Function RegCreateKeyEx Lib "AdvAPI32.dll" Alias "RegCreateKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal Reserved As Long, ByVal lpClass As String, ByVal dwOptions As Long, ByVal samDesired As Long, lpSecurityAttributes As SECURITY_ATTRIBUTES, phkResult As Long, lpdwDisposition As Long) As Long

Private Declare Function RegDeleteKey Lib "AdvAPI32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long

Public Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Public Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

Declare Function GetDriveType Lib "kernel32.dll" Alias "GetDriveTypeA" (ByVal nDrive As String) As Long

Public Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As OSVERSIONINFO) As Long

Private Declare Function FindWindow Lib "USER32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Declare Function GetLogicalDriveStrings Lib "kernel32" Alias "GetLogicalDriveStringsA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Declare Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoA" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String, ByVal cchData As Long) As Long

Declare Function SetLocaleInfo Lib "kernel32" Alias "SetLocaleInfoA" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String) As Boolean

Declare Function GetOpenFileName Lib "COMDLG32.DLL" Alias "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long

Declare Function GetUserDefaultLCID% Lib "kernel32" ()

Public Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal LpAplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long

Public Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Public Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long

Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long

Public Declare Sub SHFreeNameMappings Lib "shell32.dll" (ByVal hNameMappings As Long)

Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)

Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long

Public Function Renomear_Arquivo(cNomeAtual As String, cNovoNome As String) As Boolean
 Dim SHFileOp As New CSHFileOp
    On Error GoTo CF_Err
    
    With SHFileOp
          .ClearDestFiles
          .ClearSourceFiles
         .AddSourceFile cNomeAtual
         .AddDestFile cNovoNome
         .RenameFiles
        
    End With
    
    Renomear_Arquivo = True
   
Exit Function
CF_Err:
    MsgBox "Following error occurd while copying folder " & sFrom & vbCrLf & _
    Err.Description, vbExclamation, "Error message"

End Function

Public Function Copia_de_Arquivo(vDestino As String, vOrigem As String, vHwnd As String, Optional bSobrePorAutomaticamente As Boolean, Optional bModoSilencioso As Boolean) As Boolean
On Error GoTo Erro
Dim fileop As New CSHFileOp

 
    fileop.ParentWnd = vHwnd
    fileop.ClearSourceFiles
    fileop.ConfirmOperation = Not bSobrePorAutomaticamente
    fileop.AddSourceFile vOrigem
    fileop.ClearDestFiles
    fileop.SilentMode = bModoSilencioso
    fileop.AddDestFile vDestino
     
    'Copy the files
    If Not fileop.CopyFiles Then
        Exit Function
    End If
    Copia_de_Arquivo = True
    
Exit Function
Erro:
MsgBox Err.Description
End Function

Public Function Exclusao_de_Arquivo(vArquivo As String, vHwnd As String, Optional silencioso As Boolean, Optional confirmaop As Boolean) As Boolean
On Error GoTo Erro
Dim fileop As New CSHFileOp
    
    fileop.ParentWnd = vHwnd
    fileop.ClearSourceFiles
    fileop.ClearDestFiles
    fileop.AddSourceFile vArquivo
    fileop.SilentMode = silencioso
    fileop.ConfirmOperation = confirmaop
    
    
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

Public Function BuscaDiretorioCPU(vHwnd As String, Optional cTitulo As String) As String
Dim lpIDList As Long
Dim Path$, Title$
Dim tBrowseInfo As BrowseInfo

    If Len(Trim(cTitulo)) = 0 Then
        Title = "Selecione a pasta desejada."
    Else
        Title = cTitulo
    End If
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

Public Function FormatFileSize(ByVal Size As Double) As String
On Error GoTo skdjskj
   Dim sRet As String
   Dim nTam As Double
   Const KB& = 1024
   Const MB& = KB * KB
   ' Return size of file in kilobytes.
   nTam = Round(Size / KB, 0)
   If Size < KB Then
      sRet = Format(Size, "#,##0") & " bytes"
   Else
      Select Case nTam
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
Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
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


Public Function cGetOpenFileName(vForm As Form, Optional cFiltro As String) As String
'The code to call the Open Dialog box is in the
'fGetOpenFileName function
Dim Path$, filter$
    filter = "All Files " & IIf(Len(Trim(cFiltro)) = 0, "(*.MDF;*.LDF)", cFiltro) & Chr(0)
    Path = fGetOpenFileName(filter, vForm, "DinnamuS - Localização do Banco de Dados", CurDir, "*.*")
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
Public Function BuscaArquivo_2(vExtencao As String, vLocal As String, vMensagem, Optional bSimplesSelecao As Boolean) As Collection
On Error GoTo ksjdfkj

Set clArquivosSelecionadosMod = New Collection
Set frmListarArquivos.clLista = New Collection
frmListarArquivos.Dir1.Path = vLocal
frmListarArquivos.File1.Path = vLocal
frmListarArquivos.cTipoArquivo = vExtencao
frmListarArquivos.File1.Pattern = vExtencao
frmListarArquivos.Caption = vMensagem
'frmListarArquivos.bSelecaoSimples = bSimplesSelecao
frmListarArquivos.Show 1

Set BuscaArquivo_2 = clArquivosSelecionadosMod

Exit Function
ksjdfkj:
MsgBox Err.Description
End Function
Public Function BuscaArquivo(vForm As Form, vExtenção As String, vLocal As String, vMensagem As String, vExtencaoInicial As String, Optional bMultiSelecao As Boolean) As String
'The code to call the Open Dialog box is in the
'fGetOpenFileName function
    Dim cCurdir As String
    cCurdir = CurDir
    Dim Path$, filter$
    filter = "(" & vExtenção & ")" & Chr(0)
    Path = fGetOpenFileName(filter, vForm, vMensagem, vLocal, vExtencaoInicial, bMultiSelecao)
    ChDir cCurdir
    ChDrive cCurdir
    
    Path = Replace(Path, vbCrLf, "")
    Path = Replace(Path, vbCr, "")
    Path = Replace(Path, vbLf, "")
    i = 1
    If Path <> "Cancel" Then
        'While asc(Mid(Path, i, 1)) <> 0
        '    i = i + 1
        'Wend
        'Path = Left(Path, i - 1)
        'i = Len(Path)
        BuscaArquivo = CStr(Path)
    End If
End Function

Public Function fGetOpenFileName(filter As String, vvForm As Form, vTitulo As String, vDiretorioInicial As String, vExtInicial As String, Optional bMultiSelecao As Boolean)
'I have made this into a function so that I can use
'it from other functions.
Dim OpenFile As OPENFILENAME, Temp$
Dim Success As Long, FileTitleLength%
    'OpenFile.lpstrInitialDir = vDiretorioInicial
    OpenFile.lStructSize = Len(OpenFile)
    OpenFile.hWndOwner = vvForm.hWnd
    OpenFile.hInstance = App.hInstance
    OpenFile.lpstrFilter = filter
    OpenFile.nFilterIndex = 1
    OpenFile.lpstrInitialDir = vDiretorioInicial
    If bMultiSelecao Then
        OpenFile.lpstrFile = String$(2048, vbNullChar)
    Else
    
        OpenFile.lpstrFile = vExtInicial & String(257 - Len(Trim(vExtInicial)), 0)
    End If
    OpenFile.nMaxFile = Len(OpenFile.lpstrFile) - 1
    'OpenFile.lpstrFileTitle = OpenFile.lpstrFile
    'OpenFile.nMaxFileTitle = OpenFile.nMaxFile
    OpenFile.lpstrTitle = vTitulo
    If bMultiSelecao Then
        OpenFile.Flags = LnFlags.OFN_ALLOWMULTISELECT + OFN_EXPLORER
    End If


    Success = GetOpenFileName(OpenFile)
    If Success = 0 Then
        fGetOpenFileName = "Cancel"
    Else
        If bMultiSelecao Then
           Dim cRetorno As String
           Dim cLista As String
           Dim vrLista As Variant
           cLista = OpenFile.lpstrFile
           vrLista = Split(cLista, Chr(0))
           If UBound(vrLista) > 0 Then
              Dim cPastaAtual As String
              cPastaAtual = vrLista(0)
              cRetorno = ""
              
              If vrLista(1) = "" Then
                 cRetorno = vrLista(0)
              Else
              
                For i = 1 To UBound(vrLista) - 1
                   If vrLista(i) <> "" Then
                       cRetorno = cRetorno & IIf(Len(cRetorno) > 0, "|", "") & cPastaAtual & "\" & vrLista(i)
                   End If
                Next
              End If
           End If
           
           fGetOpenFileName = cRetorno
        Else
            fGetOpenFileName = Trim(OpenFile.lpstrFile)
        End If
    End If
End Function


Public Function VerificarSistemaOperacional() As String
On Error GoTo Erro
    Dim OSInfo As OSVERSIONINFO, PId As String
    OSInfo.dwOSVersionInfoSize = Len(OSInfo)
    Ret& = GetVersionEx(OSInfo)
    
    If Ret& = 0 Then MsgBox "Error Getting Version Information": Exit Function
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
Dim Success&, d$, x&, y&, Z&
Dim DriveLetters As String * 256
Dim Msg As String
    DriveLetters = 255
    Success = GetLogicalDriveStrings(255, DriveLetters)
On Error GoTo ErrorHandler
    Do
        x = y + 1
        Z = Z + 1
        y = InStr(x, DriveLetters, "\")
        If y > 0 Then
            d = Mid$(DriveLetters, y - 2, 3)
        Else
            cGetLogicalDriveStrings = Msg
            Exit Function
        End If
        Msg = Msg & d & " ,"
    Loop Until y = 0
ErrorHandler:
MsgBox Err.Description, "DinnamuS"
End Function

Public Function cGetDriveType(vPath As String) As String
On Error GoTo Erro
Dim Drive$, DriveType$, x&
    Drive = UCase(Left(vPath, 3))
    x = GetDriveType(Drive)
    Select Case x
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
    Dim y As SECURITY_ATTRIBUTES
    Dim Operation As Long

    res = RegCreateKeyEx(rClass, Path, 0, "", 0, KEY_ALL_ACCESS, y, hKey, Operation)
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
    Dim x As Long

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
        x = Val(NewValue)
        tmpVal = ""
        For i = 0 To 3
            tmpVal = tmpVal & Chr(x Mod 256)
            x = x \ 256
        Next
    End Select
    KeyValSize = Len(tmpVal)
    res = RegSetValueEx(hKey, sKey, 0, KeyValType, tmpVal, KeyValSize)
    If res <> 0 Then GoTo Errore
    SetRegValue = True
    RegCloseKey hKey
    Exit Function
Errore:
'    MsgBox Err.Description
    SetRegValue = False
    RegCloseKey hKey
End Function

'---------------------------------------------------------------------------------------------------




Function VerificarMidiasDisponiveis(cMidiaRequisitada As String) As Boolean
On Error GoTo djskdjks

Dim cMidias As String
Dim bRetorno As Boolean
cMidias = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Midias_Backup"))
If Len(Trim(cMidias)) = 0 Then
   bRetorno = True
Else
    If cMidias Like "*" & Trim(Replace(cGetDriveType(cMidiaRequisitada), "drive.", "")) & "*" Then
        bRetorno = True
     End If
End If
VerificarMidiasDisponiveis = bRetorno

Exit Function
djskdjks:
MsgBox Err.Description

End Function


Function VerSeDiretorioExiste(cCaminho As String) As Boolean
On Error GoTo sdsjkjk

If GetAttr(cCaminho) = 16 Or GetAttr(cCaminho) = 22 Then
   VerSeDiretorioExiste = True
End If

'If Len(Trim(Dir(cCaminho))) = 0 Then
'   VerSeDiretorioExiste = True
'End If

Exit Function
sdsjkjk:

End Function

Function CriarArquivo_FSO(cNomeArquivo As String) As TextStream
On Error GoTo skdjskjd

Dim fsoArq As New Scripting.FileSystemObject

Set CriarArquivo_FSO = fsoArq.CreateTextFile(cNomeArquivo, True)

Exit Function
skdjskjd:
MsgBox Err.Description

End Function


Function AbrirArquivo_FSO(cNomeArquivo As String) As TextStream
On Error GoTo kdskjdk

Dim fsoArq As New Scripting.FileSystemObject
 
Set AbrirArquivo_FSO = fsoArq.OpenTextFile(cNomeArquivo, ForAppending, True)

Exit Function
kdskjdk:
MsgBox Err.Description

End Function

Function LerArquivo_FSO(cNomeArquivo As String) As String
On Error GoTo kdskjdk

Dim fsoArq As New Scripting.FileSystemObject
Dim texto As TextStream
Set texto = fsoArq.OpenTextFile(cNomeArquivo, ForReading)

LerArquivo_FSO = texto.ReadAll()

Exit Function
kdskjdk:
MsgBox Err.Description

End Function



Function Arredondar(nValor As Currency) As Currency
On Error GoTo skdjskj





Exit Function
skdjskj:
MsgBox Err.Description

End Function

Public Function Arredonda(ByVal Value As Double, ByVal _
    digits As Integer) As Double
On Error GoTo skjdskj
Dim Shift As Double

    
    Arredonda = Int(Value * 10 ^ digits + 1 / 2) / 10 ^ digits
Exit Function
skjdskj:
MsgBox Err.Description
End Function



 



Public Function NativeGetVersion() As String
    Dim tOSVw(&H54)     As Long
    tOSVw(0) = &H54 * &H4
    Call RtlGetVersion(tOSVw(0))
    NativeGetVersion = Join(Array(tOSVw(4), tOSVw(1), tOSVw(2)), ".")
End Function

Public Function VersionToName(ByRef sVersion As String) As String
    Select Case sVersion
        Case "1.0.0":     VersionToName = "Windows 95"
        Case "1.1.0":     VersionToName = "Windows 98"
        Case "1.9.0":     VersionToName = "Windows Millenium"
        Case "2.3.0":     VersionToName = "Windows NT 3.51"
        Case "2.4.0":     VersionToName = "Windows NT 4.0"
        Case "2.5.0":     VersionToName = "Windows 2000"
        Case "2.5.1":     VersionToName = "Windows XP"
        Case "2.5.3":     VersionToName = "Windows 2003 (SERVER)"
        Case "2.6.0":     VersionToName = "Windows Vista"
        Case "2.6.1":     VersionToName = "Windows 7"
        Case Else:        VersionToName = "Unknown"
    End Select
End Function
Function FileToBlob(fld As ADODB.Field, Filename As String, _
    Optional ChunkSize As Long = 8192) As Boolean
    On Error GoTo skjdskjdk
    
    Dim FNum As Integer, BytesLeft As Long, bytes As Long
    Dim tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    If (fld.Attributes And adFldLong) = 0 Then
        Err.Raise 1001, , "Field doesn't support the GetChunk method."
    End If
    ' Open the file; raise an error if the file doesn't exist.
    If Dir$(Filename) = "" Then Err.Raise 53, , "File not found"
    
    FNum = FreeFile
    Open Filename For Binary As FNum
    ' Read the file in chunks, and append data to the field.
    BytesLeft = LOF(FNum)
    Do While BytesLeft
        bytes = BytesLeft
        If bytes > ChunkSize Then bytes = ChunkSize
        ReDim tmp(1 To bytes) As Byte
        Get #1, , tmp
        fld.AppendChunk tmp
        BytesLeft = BytesLeft - bytes
    Loop
    
    Close #FNum
    
    FileToBlob = True
    
Exit Function
skjdskjdk:
MsgBox Err.Description
End Function



Function BlobToFile(fld As ADODB.Field, Filename As String, Optional ChunkSize As Long = 8192) As Boolean
On Error GoTo skdjskj
    Dim FNum As Integer, BytesLeft As Long, bytes As Long
    Dim tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    If (fld.Attributes And adFldLong) = 0 Then
        Err.Raise 1001, , "Field doesn't support the GetChunk method."
    End If
    ' Open the file;, delete it firstoverwrite it if necessary.' Delete the
    ' file if it exists already, then create a new one.
    If Dir$(Filename) <> "" Then Kill Filename
    
    FNum = FreeFile
    Open Filename For Binary As FNum
    ' Read the field's contents, and write it the data to the file.
    BytesLeft = fld.ActualSize
    
    Do While BytesLeft
        bytes = BytesLeft
        If bytes > ChunkSize Then bytes = ChunkSize
        tmp = fld.GetChunk(bytes)
        Put #FNum, , tmp
        BytesLeft = BytesLeft - bytes
    Loop
    
    Close #FNum
    
    BlobToFile = True
Exit Function
skdjskj:
MsgBox Err.Description
 Close #FNum
End Function

