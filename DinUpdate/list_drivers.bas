Attribute VB_Name = "so_listardrivers"
Public Declare Function GetLogicalDriveStrings Lib "kernel32" Alias "GetLogicalDriveStringsA" _
       (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long


Public Declare Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" _
       (ByVal nDrive As String) As Long

'No Form
'Form_Activate
'Não use no load
Function ListarDriver(bUnidadesFixas As Boolean) As Collection
On Error GoTo kjdksjdk

Dim clRetorno As New Collection

Dim sDriveCD As String
Dim sCD
allDrives$ = Space$(64)
'Form1.Cls
Ret& = GetLogicalDriveStrings(Len(allDrives$), allDrives$)
allDrives$ = Left$(allDrives$, Ret&)
Do
   pos% = InStr(allDrives$, Chr$(0))
     If pos% Then
        JustOneDrive$ = Left$(allDrives$, pos% - 1)
        allDrives$ = Mid$(allDrives$, pos% + 1, Len(allDrives$))
        DriveType& = GetDriveType(JustOneDrive$)
        If DriveType& = 2 And Not bUnidadesFixas Then
           'Print UCase$(JustOneDrive$) & " Unidade de Disco Removível"
           sDriveCD = UCase$(JustOneDrive$)
           
        ElseIf DriveType& = 3 Then
           'Print UCase$(JustOneDrive$) & " Unidade de Disco Fixo"
           sDriveCD = UCase$(JustOneDrive$)
        ElseIf DriveType& = 4 And Not bUnidadesFixas Then
           'Print UCase$(JustOneDrive$) & " Unidade de Drive Remoto"
           sDriveCD = UCase$(JustOneDrive$)
        ElseIf DriveType& = 5 And Not bUnidadesFixas Then
           'Print UCase$(JustOneDrive$) & " Unidade de CD-Rom"
           sDriveCD = UCase$(JustOneDrive$)
        ElseIf DriveType& = 6 And Not bUnidadesFixas Then
           'Print UCase$(JustOneDrive$) & " Ramdisk"
           sDriveCD = UCase$(JustOneDrive$)
        End If
        If Len(Trim(sDriveCD)) > 0 Then
           clRetorno.Add sDriveCD
        End If
        
     End If
Loop Until allDrives$ = ""

Set ListarDriver = clRetorno

Exit Function
kjdksjdk:
MsgBox Err.Description

End Function
