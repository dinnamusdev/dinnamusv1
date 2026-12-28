Attribute VB_Name = "modulo_dao"
'Public SQLDinnamus As New SQLDMO.sqlServer
Public Conexao As New ADODB.Connection


Public Function IniciarConexao(Optional cCFG_Servidor As String, Optional cCFG_Usuario As String, Optional cCFG_Senha As String, Optional cCFG_Banco As String) As Boolean
On Error GoTo skdjsk

Dim cStringCNX As String

If Len(Trim(cCFG_Servidor)) > 0 Then
   CFG_Servidor = cCFG_Servidor
   CFG_Usuario = cCFG_Usuario
   CFG_Senha = cCFG_Senha
   CFG_Banco = cCFG_Banco
Else
   ' MsgBox "1"
   CFG_Servidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1"))
   CFG_Usuario = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Login"))
   CFG_Senha = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Senha"))
   If CFG_ModoTrabalho = "DINNAMUS" Then
      CFG_Banco = "DINNAMUS_UPDATE"
   Else
      CFG_Banco = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Banco"))
   End If
   'MsgBox "2"
End If

cStringCNX = "Provider=sqloledb;Password=" & CFG_Senha & ";User ID=" & CFG_Usuario & ";Initial Catalog=" & CFG_Banco & ";Data Source=" & CFG_Servidor

Conexao = New ADODB.Connection

Conexao.Open cStringCNX
Conexao.CursorLocation = adUseClient

IniciarConexao = True

Exit Function
skdjsk:
MsgBox Err.Description & vbCrLf & cStringCNX, vbExclamation, "IniciarConexao"
End Function



