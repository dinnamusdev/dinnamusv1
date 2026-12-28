Attribute VB_Name = "FuncoesCrystal"
Function LogarRelatorio(tmpRelatorio As CrystalReport)
On Error GoTo kjdkfjdkj


Dim clDadosServidor As New Collection
Dim cServidor As String: Dim cBanco As String: Dim cLogin As String: Dim cSenha As String
Set clDadosServidor = DadosServidor_SQL_DinnamuS()
cServidor = clDadosServidor(1)
cBanco = clDadosServidor(2)
cLogin = clDadosServidor(3)
cSenha = clDadosServidor(4)

ret = tmpRelatorio.LogOnServer("pdssql.dll", cServidor, cBanco, cLogin, cSenha)

'tmpRelatorio.RetrieveSQLQuery
                              
nIndice = tmpRelatorio.RetrieveLogonInfo
For i = 0 To nIndice - 1
    tmpRelatorio.LogonInfo(i) = "dsn=" & cServidor & _
                                  ";dsq=" & cBanco & _
                                  ";uid=" & cLogin & ";"
Next
Dim nTotSubReport As Integer
nTotSubReport = tmpRelatorio.GetNSubreports
For i = 0 To nTotSubReport - 1
    tmpRelatorio.SubreportToChange = tmpRelatorio.GetNthSubreportName(i)
    tmpRelatorio.Connect = "dsn=" & cServidor & _
                        ";dsq=" & cBanco & _
                        ";uid=" & cLogin & ";"
Next

tmpRelatorio.SubreportToChange = ""

tmpRelatorio.WindowState = crptMaximized
 
Exit Function


kjdkfjdkj:
MsgBox Err.Description
Resume Next
End Function

Function DadosServidor_SQL_DinnamuS() As Collection
On Error GoTo skdjskdj
Dim tmpColection As New Collection

tmpColection.Add Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo"))
tmpColection.Add Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco"))
tmpColection.Add Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login"))
tmpColection.Add Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha"))


Set DadosServidor_SQL_DinnamuS = tmpColection

Exit Function
skdjskdj:
MsgBox Err.Description
End Function

