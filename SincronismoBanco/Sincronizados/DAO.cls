VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Private rstTMp As New ADODB.Recordset
Private cnConexao As New ADODB.Connection
Private cStringConexao As String
Private Function StringConexao(Optional sServidorSQL As ServidorSQL)

cStringConexao = "Provider=SQLOLEDB.1;Password=" & sServidorSQL.Senha & ";Persist Security Info=True;User ID=" & sServidorSQL.Usuario & ";Initial Catalog=" & sServidorSQL.Banco & ";Data Source=" & sServidorSQL.Host

StringConexao = cStringConexao

End Function
Private Function Conexao(sServidorSQL As ServidorSQL) As ADODB.Connection
On Error GoTo skdskjk

If cnConexao.State = 0 Then InicializaConexao (sServidorSQL)

Set Conexao = cnConexao

Exit Function
skdskjk:
MsgBox Err.Description
End Function
Public Function InicializaConexao(sServidorSQL As ServidorSQL) As Boolean
On Error GoTo ksjdksj

cnConexao.CursorLocation = adUseClient
cnConexao.Open StringConexao(sServidorSQL)

InicializaConexao = True

Exit Function
ksjdksj:
MsgBox Err.Description
End Function

Public Function ExecutarSQL(cComandoSQL) As Boolean
On Error GoTo jdhsj


cnConexao.Execute cComandoSQL

ExecutarSQL = True


Exit Function
jdhsj:
MsgBox Err.Description
End Function


Public Function GerarResultSet(cComandoSQL) As ADODB.Recordset
On Error GoTo jdhsj

Set rstTMp = New ADODB.Recordset

rstTMp.Open cComandoSQL, cnConexao, adOpenDynamic, adLockOptimistic

Set GerarResultSet = rstTMp

Exit Function
jdhsj:
MsgBox Err.Description
End Function


Public Function TerminaConexao() As Boolean
On Error GoTo djskjk

cnConexao.Close

Set cnConexao = Nothing

Exit Function
djskjk:
MsgBox Err.Description

End Function


