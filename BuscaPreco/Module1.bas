Attribute VB_Name = "Module1"
Private cnConexao As New ADODB.Recordset

Sub main()
On Error GoTo aksjdkasjk
If Not InicializarConexao() Then
   MsgBox "Não foi possível iniciar a conexão com o banco"
   End
End If
Exit Sub
aksjdkasjk:
MsgBox Err.Description

End Sub

Function InicializarStringConexao() As String
On Error GoTo aksjdkasjk
Dim vSource As String, vCatalog As String, vPassWord As String, vId As String
Dim vStringConect  As String
vSource = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo"))
vCatalog = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco"))
vId = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login"))
vPassWord = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha"))


vStringConect = "Provider=SQLOLEDB.1;Password=" & vPassWord & _
                    ";Persist Security Info=True;User ID=" & vId & _
                    ";Initial Catalog=" & vCatalog & _
                    ";Data Source=" & vSource


InicializarStringConexao = vStringConect

Exit Sub
aksjdkasjk:
MsgBox Err.Description


End Function


Function InicializarConexao() As Boolean
On Error GoTo skjskjk

cnConexao.CursorLocation = adUseClient

cnConexao.Open InicializarStringConexao

InicializarConexao = True

Exit Function
skjskjk:
MsgBox Err.Description
End Function

    

