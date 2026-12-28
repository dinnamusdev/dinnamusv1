Attribute VB_Name = "so_add_user"
Const NERR_BASE = 2100
Const ERROR_ACCESS_DENIED = 5&
Const NERR_GroupExists = (NERR_BASE + 123)
Const NERR_InvalidComputer = (NERR_BASE + 251)
Const NERR_NotPrimary = (NERR_BASE + 126)
Const NERR_PasswordTooShort = (NERR_BASE + 145)
Const NERR_UserExists = (NERR_BASE + 124)
Const NERR_UserNotFound = (NERR_BASE + 121)

' for dwPriv
Const USER_PRIV_MASK = &H3
Const USER_PRIV_GUEST = &H0
Const USER_PRIV_USER = &H1
Const USER_PRIV_ADMIN = &H2

' for dwFlags
Const UF_SCRIPT = &H1
Const UF_ACCOUNTDISABLE = &H2
Const UF_HOMEDIR_REQUIRED = &H8
Const UF_LOCKOUT = &H10
Const UF_PASSWD_NOTREQD = &H20
Const UF_PASSWD_CANT_CHANGE = &H40
Const UF_NORMAL_ACCOUNT = &H200  ' Needs to be ORed with the
Const UF_DONT_EXPIRE_PASSWD = &H10000
' other flags
'.. .. ..
'.. .. ..

Private Type USER_INFO_0          ' Level 0
  ptrname As Long
End Type

Private Type USER_INFO_1          ' Level 1
  ptrname As Long
  ptrPassword As Long
  dwPasswordAge As Long
  dwPriv As Long
  ptrHomeDir As Long
  ptrcomment As Long
  dwFlags As Long
  ptrScriptPath As Long
End Type

Private Declare Function NetAPIBufferFree Lib "NETAPI32.dll" Alias _
    "NetApiBufferFree" (ByVal Ptr As Long) As Long

Private Declare Function NetAPIBufferAllocate Lib "NETAPI32.dll" Alias _
    "NetApiBufferAllocate" (ByVal ByteCount As Long, Ptr As Long) As Long

Private Declare Function StrToPtr Lib "kernel32" Alias "lstrcpyW" _
    (ByVal Ptr As Long, Source As Byte) As Long

' Add using Level 1 user/group structure
Private Declare Function NetUserAdd1 Lib "NETAPI32.dll" Alias "NetUserAdd" _
    (servername As Byte, ByVal level As Long, Buffer As USER_INFO_1, ParmError As Long) As Long

Private Declare Function NetUserDel Lib "NETAPI32.dll" (servername As Byte, _
    UserName As Byte) As Long

Function DelUser(ByVal servername As String, ByVal UserName As String) As Long
  Dim UNArray() As Byte, SNArray() As Byte
  UNArray = UserName & vbNullChar
  SNArray = servername & vbNullChar
  DelUser = NetUserDel(SNArray(0), UNArray(0))
End Function

Function AddUser(ByVal servername As String, ByVal UserName As String, _
  ByVal PWD As String) As Boolean
On Error GoTo skdjskj
  Dim result As Long, UNPtr As Long, PWDPtr As Long, ParmError As Long
  Dim SNArray() As Byte, UNArray() As Byte, PWDArray() As Byte
  Dim UserStruct As USER_INFO_1
  '
  ' Move to byte arrays
  '
  SNArray = servername & vbNullChar
  UNArray = UserName & vbNullChar
  PWDArray = PWD & vbNullChar
  '
  ' Allocate buffer space
  '
  result = NetAPIBufferAllocate(UBound(UNArray) + 1, UNPtr)
  result = NetAPIBufferAllocate(UBound(PWDArray) + 1, PWDPtr)
  '
  ' Copy arrays to the buffer
  '
  result = StrToPtr(UNPtr, UNArray(0))
  result = StrToPtr(PWDPtr, PWDArray(0))
  '
  ' Fill the structure
  '
  With UserStruct
    .ptrname = UNPtr
    .ptrPassword = PWDPtr
    .dwPasswordAge = 3
    .dwPriv = USER_PRIV_USER
    .ptrHomeDir = 0
    .ptrcomment = 0
    .dwFlags = UF_NORMAL_ACCOUNT Or UF_SCRIPT Or UF_DONT_EXPIRE_PASSWD
    .ptrScriptPath = 0
  End With
  '
  ' Add the user
  '
  result = NetUserAdd1(SNArray(0), 1, UserStruct, ParmError)
  
  If result <> 0 Then
    Debug.Print "Error " & result & " in parameter " & ParmError _
        & " when adding user " & UserName
  Else
    AddUser = True
  End If
  '
  ' Release buffers from memory
  '
  result = NetAPIBufferFree(UNPtr)
  result = NetAPIBufferFree(PWDPtr)

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function GetError(errCode As Long) As String
  Select Case errCode
    Case NERR_InvalidComputer
      GetError = "The computer name is invalid."
    Case NERR_NotPrimary
      GetError = "The operation is allowed only on the primary domain controller of the domain."
    Case NERR_PasswordTooShort
      GetError = "The password is shorter than required according to policy."
    Case NERR_UserExists
      GetError = "The user name already exists."
    Case NERR_GroupExists
      GetError = "The group name already exists."
    Case NERR_UserNotFound
      GetError = "The user name could not be found."
    Case ERROR_ACCESS_DENIED
      GetError = "Access is denied"
    Case Else
      GetError = "Error#" & Err.LastDllError
  End Select
End Function

Public Sub teste_add_user()
  Dim Ret As Long

  '//Note: If server is remote machine then you must specify name starting with "\\"
  '//You can leave servername blank or put "." if its local machine
  Ret = AddUser(".", "dinupdate", "dti180")
  If Ret = 0 Then
    MsgBox "User added", vbInformation
  Else
    MsgBox GetError(Ret)
    Exit Sub
  End If

  Ret = MsgBox("Do you want to delete the user which you just added?", vbQuestion + vbYesNo)
  If Ret = vbYes Then
    Ret = DelUser(".", "dinupdate")
    If Ret = 0 Then
      MsgBox "User Deleted", vbInformation
    Else
      MsgBox GetError(Ret)
      Exit Sub
    End If
  End If
End Sub
