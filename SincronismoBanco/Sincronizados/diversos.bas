Attribute VB_Name = "DAO"
Private rstTMp As New ADODB.Recordset
Public cnConexao As New ADODB.Connection
Private cStringConexao As String
Private Function StringConexao(Optional sServidorSQL As ServidorSQL)

If sServidorSQL Is Nothing Then
   If Len(Trim(cStringConexao)) = 0 Then
      cStringConexao = "Provider=SQLOLEDB.1;Password=dti;Persist Security Info=True;User ID=dinnamus;Initial Catalog=TESTE;Data Source=55EA4FA830E24A1"
   End If
Else
    cStringConexao = "Provider=SQLOLEDB.1;Password=" & sServidorSQL.Senha & ";Persist Security Info=True;User ID=" & sServidorSQL.Usuario & ";Initial Catalog=" & sServidorSQL.Banco & ";Data Source=" & sServidorSQL.Host
End If
StringConexao = cStringConexao

End Function
Function Conexao() As ADODB.Connection
On Error GoTo skdskjk

If cnConexao.State = 0 Then InicializaConexao

Set Conexao = cnConexao

Exit Function
skdskjk:
MsgBox Err.Description
End Function
Function InicializaConexao() As Boolean
On Error GoTo ksjdksj
cnConexao.CursorLocation = adUseClient
cnConexao.Open StringConexao()

InicializaConexao = True

Exit Function
ksjdksj:
MsgBox Err.Description
End Function

Function ExecutarSQL(cComandoSQL) As Boolean
On Error GoTo jdhsj


cnConexao.Execute cComandoSQL

ExecutarSQL = True


Exit Function
jdhsj:
MsgBox Err.Description
End Function


Function GerarResultSet(cComandoSQL) As ADODB.Recordset
On Error GoTo jdhsj

Set rstTMp = New ADODB.Recordset

rstTMp.Open cComandoSQL, Conexao(), adOpenDynamic, adLockOptimistic

Set GerarResultSet = rstTMp

Exit Function
jdhsj:
MsgBox Err.Description
End Function


Function TerminaConexao() As Boolean
On Error GoTo djskjk

cnConexao.Close

Set cnConexao = Nothing

Exit Function
djskjk:
MsgBox Err.Description

End Function
