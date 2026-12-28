Attribute VB_Name = "so_add_user_grupo"
Const NERR_BASE = 2100
Const ERROR_ACCESS_DENIED = 5&
Const NERR_GroupNotFound As Long = (NERR_BASE + 120)
Const ERROR_NO_SUCH_MEMBER As Long = 1387&
Const ERROR_MEMBER_IN_ALIAS As Long = 1378&
Const ERROR_INVALID_MEMBER As Long = 1388&

Private Type GROUP_INFO_1
  ptrname As Long
  ptrcomment As Long
End Type

Private Type LOCALGROUP_MEMBERS_INFO_3
  lgrmi3_domainandname As Long
End Type

'//
Private Declare Function NetAPIBufferFree Lib "NETAPI32.dll" Alias _
    "NetApiBufferFree" (ByVal Ptr As Long) As Long
Private Declare Function NetAPIBufferAllocate Lib "NETAPI32.dll" Alias _
    "NetApiBufferAllocate" (ByVal ByteCount As Long, Ptr As Long) As Long
Private Declare Function StrToPtr Lib "kernel32" Alias "lstrcpyW" _
    (ByVal Ptr As Long, Source As Byte) As Long

'//global group functions
Private Declare Function NetGroupAdd1 Lib "NETAPI32.dll" Alias "NetGroupAdd" _
    (servername As Byte, ByVal level As Long, Buffer As GROUP_INFO_1, ParmError As Long) As Long
Private Declare Function NetGroupDel Lib "NETAPI32.dll" _
    (servername As Byte, GroupName As Byte) As Long
Private Declare Function NetGroupAddUser Lib "NETAPI32.dll" _
    (servername As Byte, GroupName As Byte, UserName As Byte) As Long
Private Declare Function NetGroupDelUser Lib "NETAPI32.dll" _
    (servername As Byte, GroupName As Byte, UserName As Byte) As Long

'//local group functions
Private Declare Function NetLocalGroupAdd1 Lib "NETAPI32.dll" Alias "NetLocalGroupAdd" _
    (servername As Byte, ByVal level As Long, Buffer As GROUP_INFO_1, ParmError As Long) As Long
Private Declare Function NetLocalGroupDel Lib "NETAPI32.dll" _
    (servername As Byte, GroupName As Byte) As Long
Private Declare Function NetLocalGroupAddMembers Lib "NETAPI32.dll" _
    (servername As Byte, GroupName As Byte, _
    ByVal level As Long, buf As LOCALGROUP_MEMBERS_INFO_3, ByVal totalentries As Long) As Long
Private Declare Function NetLocalGroupDelMembers Lib "NETAPI32.dll" _
    (servername As Byte, GroupName As Byte, _
    ByVal level As Long, buf As LOCALGROUP_MEMBERS_INFO_3, ByVal totalentries As Long) As Long

Function AddUsersToGroup(ByVal servername As String, ByVal GroupName As String, _
  Users() As String, Optional IsLocalGroup As Boolean = True) As Long

  On Error GoTo errHandler

  Dim UNPtr() As Long, nUsers As Long, i As Long
  Dim SNArray() As Byte, GNArray() As Byte, UNArray() As Byte
  Dim ULocalArray() As LOCALGROUP_MEMBERS_INFO_3

  ' Move to byte arrays
  SNArray = IIf(Left(servername, 2) = "\\", servername & vbNullChar, "\\" & servername & vbNullChar)
  GNArray = GroupName & vbNullChar

  nUsers = UBound(Users) + 1

  If IsLocalGroup = True Then
    ReDim ULocalArray(nUsers - 1)  '//Resize the array to hold all user info
    ReDim UNPtr(nUsers - 1)  '//Resize the array to hold pointers to name strings

    For i = 0 To nUsers - 1
      If InStr(1, Users(i), "\") >= 1 Then
        UNArray = Users(i) & vbNullChar  '//domainname included (e.g. mydomain\user1)
      Else
        UNArray = "\" & Users(i) & vbNullChar  '//domainname not included so just add "\"
      End If

      result = NetAPIBufferAllocate(UBound(UNArray) + 1, UNPtr(i))
      result = StrToPtr(UNPtr(i), UNArray(0))

      '//ok assign the pointer which contains <domain>\<username> (e.g. mydomain\testuser1)
      ULocalArray(i).lgrmi3_domainandname = UNPtr(i)
    Next
    '//Add n users in one API call
    AddUsersToGroup = NetLocalGroupAddMembers(SNArray(0), GNArray(0), 3, ULocalArray(0), nUsers)
    For i = 0 To nUsers - 1
      Call NetAPIBufferFree(UNPtr(i))
    Next
  Else
    '//Unlike NetLocalGroupAddMembers here you have to execute NetGroupAddUser API n times to add n users
    For i = 0 To nUsers - 1
      If InStr(1, Users(i), "\") >= 1 Then
        UNArray = Users(i) & vbNullChar  '//domainname included (e.g. mydomain\user1)
      Else
        UNArray = "\" & Users(i) & vbNullChar  '//domainname not included so just add "\"
      End If

      AddUsersToGroup = NetGroupAddUser(SNArray(0), GNArray(0), UNArray(0))
      Debug.Print AddUsersToGroup
    Next
  End If

errHandler:
End Function

Function DelUsersFromGroup(ByVal servername As String, ByVal GroupName As String, _
  Users() As String, Optional IsLocalGroup As Boolean = True) As Long

  On Error GoTo errHandler

  Dim UNPtr() As Long, nUsers As Long, i As Long
  Dim SNArray() As Byte, GNArray() As Byte, UNArray() As Byte
  Dim ULocalArray() As LOCALGROUP_MEMBERS_INFO_3

  ' Move to byte arrays
  SNArray = IIf(Left(servername, 2) = "\\", servername & vbNullChar, "\\" & servername & vbNullChar)
  GNArray = GroupName & vbNullChar

  nUsers = UBound(Users) + 1

  If IsLocalGroup = True Then
    ReDim ULocalArray(nUsers - 1)  '//Resize the array to hold all user info
    ReDim UNPtr(nUsers - 1)  '//Resize the array to hold pointers to name strings

    For i = 0 To nUsers - 1
      If InStr(1, Users(i), "\") >= 1 Then
        UNArray = Users(i) & vbNullChar  '//domainname included (e.g. mydomain\user1)
      Else
        UNArray = "\" & Users(i) & vbNullChar  '//domainname not included so just add "\"
      End If

      result = NetAPIBufferAllocate(UBound(UNArray) + 1, UNPtr(i))
      result = StrToPtr(UNPtr(i), UNArray(0))

      '//ok assign the pointer which contains <domain>\<username> (e.g. mydomain\testuser1)
      ULocalArray(i).lgrmi3_domainandname = UNPtr(i)
    Next
    '//Add n users in one API call
    DelUsersFromGroup = NetLocalGroupDelMembers(SNArray(0), GNArray(0), 3, ULocalArray(0), nUsers)

    For i = 0 To nUsers - 1
      Call NetAPIBufferFree(UNPtr(i))
    Next
  Else
    '//Unlike NetLocalGroupAddMembers here you have to execute NetGroupAddUser API n times to add n users
    For i = 0 To nUsers - 1
      If InStr(1, Users(i), "\") >= 1 Then
        UNArray = Users(i) & vbNullChar  '//domainname included (e.g. mydomain\user1)
      Else
        UNArray = "\" & Users(i) & vbNullChar  '//domainname not included so just add "\"
      End If

      DelUsersFromGroup = NetGroupDelUser(SNArray(0), GNArray(0), UNArray(0))
    Next
  End If

errHandler:
End Function

Function AddGroup(ByVal servername As String, ByVal GroupName As String, _
  ByVal GroupComment As String, Optional IsLocalGroup As Boolean = True) As Long

  Dim result As Long, GNPtr As Long, GCPtr As Long, ParmError As Long
  Dim SNArray() As Byte, GNArray() As Byte, GCArray() As Byte
  Dim GroupStruct As GROUP_INFO_1
  '
  ' Move to byte arrays
  '
  SNArray = servername & vbNullChar
  GNArray = GroupName & vbNullChar
  GCArray = GroupComment & vbNullChar

  '
  ' Allocate buffer space
  '
  result = NetAPIBufferAllocate(UBound(GNArray) + 1, GNPtr)
  result = NetAPIBufferAllocate(UBound(GCArray) + 1, GCPtr)
  '
  ' Copy arrays to the buffer
  '
  result = StrToPtr(GNPtr, GNArray(0))
  result = StrToPtr(GCPtr, GCArray(0))

  '
  ' Fill the structure
  '
  With GroupStruct
    .ptrname = GNPtr
    .ptrcomment = GCPtr
  End With
  '
  ' Add the Group
  '
  If IsLocalGroup = False Then
    result = NetGroupAdd1(SNArray(0), 1, GroupStruct, ParmError)
  Else
    result = NetLocalGroupAdd1(SNArray(0), 1, GroupStruct, ParmError)
  End If

  AddGroup = result
  If result <> 0 Then
    Debug.Print "Error " & result & " in parameter " & ParmError _
        & " when adding group " & GroupName
  End If
  '
  ' Release buffers from memory
  '
  result = NetAPIBufferFree(GNPtr)
  result = NetAPIBufferFree(GCPtr)
End Function

Function DelGroup(ByVal servername As String, ByVal GroupName As String, _
  Optional IsLocalGroup As Boolean = True) As Long

  Dim GNArray() As Byte, SNArray() As Byte
  GNArray = GroupName & vbNullChar
  SNArray = servername & vbNullChar
  If IsLocalGroup = True Then
    DelGroup = NetLocalGroupDel(SNArray(0), GNArray(0))
  Else
    DelGroup = NetGroupDel(SNArray(0), GNArray(0))
  End If
End Function

Function GetError(errCode As Long) As String
  Select Case errCode
    Case NERR_GroupNotFound
      GetError = "The local group specified by the groupname parameter does not exist."
    Case ERROR_INVALID_MEMBER
      GetError = "One or more of the members cannot be added because their " & _
          "account type is invalid. No new members were added."
    Case ERROR_MEMBER_IN_ALIAS
      GetError = "One or more of the members specified were already members " & _
          "of the local group. No new members were added."
    Case ERROR_NO_SUCH_MEMBER
      GetError = "One or more of the members specified do not exist. " & _
          "Therefore, no new members were added."
    Case ERROR_ACCESS_DENIED
      GetError = "Access is denied"
    Case Else
      GetError = "Error#" & Err.LastDllError
  End Select
End Function

Public Sub teste_add_user_group()
  Dim Ret As Long

  '========================================
  '[1] Create a local/global group
  '========================================
  '//Note: If server is remote machine then you must specify name starting with "\\"
  '//You can leave servername blank or put "." if its local machine
  'ret = AddGroup(".", "TestGroup1", "This is jsut testing group", True)

  'If ret = 0 Then
  '  MsgBox "Group added", vbInformation
  'Else
  '  MsgBox GetError(ret)
  'End If

  '========================================
  '[2] Add users to local/global group
  '========================================

  '//Add guest to TestGroup1 group
  '//Note: By default guest user is created when u install so its easy for demo

  '//To Add Multiple users
  'Dim Users(2) As String
  'Users(0) = "it100626\User1"
  'Users(1) = "it100626\User2"
  'Users(2) = "it100626\User2"

  Dim UsersToAdd(0) As String
  'Users(0) = "mymachine\guest" 'or "guest" or "\guest
  UsersToAdd(0) = "dinupdate"
  'UsersToAdd(1) = "administrator"

  Ret = AddUsersToGroup(".", "Administradores", UsersToAdd, True)

  If Ret = 0 Then
    MsgBox "User added to group", vbInformation
  Else
    MsgBox GetError(Ret)
  End If

  '========================================
  '[3] Remove users from local/global group
  '========================================
  Ret = MsgBox("Do you want to remove user(s) from the group which you just added?", vbQuestion + vbYesNo)
  If Ret = vbYes Then

    Dim UsersToRemove(0) As String
    'Users(0) = "mymachine\guest" 'or "guest" or "\guest
    UsersToRemove(0) = "guest"

    Ret = DelUsersFromGroup(".", "TestGroup1", UsersToRemove, True)

    If Ret = 0 Then
      MsgBox "User removed from group", vbInformation
    Else
      MsgBox GetError(Ret)
    End If
  End If

  '========================================
  '[4] Delete local/global group
  '========================================
  Ret = MsgBox("Do you want to delete the Group which you just added?", vbQuestion + vbYesNo)
  If Ret = vbYes Then
    Ret = DelGroup(".", "TestGroup1", True)
    If Ret = 0 Then
      MsgBox "Group Deleted", vbInformation
    Else
      MsgBox GetError(Ret)
    End If
  End If
End Sub
