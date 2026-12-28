VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DAO_Generico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"clDaoDinnamus"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private cMensagemErro As String
Private rstTMp As New ADODB.Recordset
Private cnConexao As New ADODB.Connection
Private cStringConexao As String
Private Sub Set_MensagemErro(cMensagem As String)
        cMensagemErro = cMensagem
End Sub
Public Function MensagemErro() As String
       MensagemErro = cMensagemErro
End Function


Private Function StringConexao(Optional sServidorSQL As ServidorSQL)

cStringConexao = "Provider=SQLOLEDB.1;Password=" & sServidorSQL.Senha & ";Persist Security Info=True;User ID=" & sServidorSQL.Usuario & ";Initial Catalog=" & sServidorSQL.Banco & ";Data Source=" & sServidorSQL.Host

StringConexao = cStringConexao

End Function
Private Function Conexao(sServidorSQL As ServidorSQL) As ADODB.Connection
On Error GoTo skdskjk
Set_MensagemErro ""
If cnConexao.State = 0 Then InicializaConexao (sServidorSQL)

Set Conexao = cnConexao

Exit Function
skdskjk:
Set_MensagemErro Err.Description
End Function
Public Function InicializaConexao(sServidorSQL As ServidorSQL, Optional nTimeout As Integer) As Boolean
On Error GoTo ksjdksj
cMensagemErro = ""
cnConexao.CursorLocation = adUseClient
If nTimeout > 0 Then
  cnConexao.CommandTimeout = nTimeout
End If

cnConexao.Open StringConexao(sServidorSQL)

InicializaConexao = True

Exit Function
ksjdksj:
Set_MensagemErro Err.Description
End Function

Public Function ExecutarSQL(cComandoSQL) As Boolean
On Error GoTo jdhsj
Set_MensagemErro ""

cnConexao.Execute cComandoSQL

ExecutarSQL = True


Exit Function
jdhsj:
Set_MensagemErro Err.Description
End Function


Public Function GerarResultSet(cComandoSQL) As ADODB.Recordset
On Error GoTo jdhsj
Set_MensagemErro ""
Set rstTMp = New ADODB.Recordset

rstTMp.Open cComandoSQL, cnConexao, adOpenDynamic, adLockOptimistic

Set GerarResultSet = rstTMp

Exit Function
jdhsj:
Set_MensagemErro Err.Description
End Function
Public Function ObjetoConexao() As ADODB.Connection
On Error GoTo skjdskdj

Set ObjetoConexao = cnConexao


Exit Function
skjdskdj:
MsgBox Err.Description

End Function

Public Function TerminaConexao() As Boolean
On Error GoTo djskjk
Set_MensagemErro ""
cnConexao.Close

Set cnConexao = Nothing

TerminaConexao = True

Exit Function
djskjk:
Set_MensagemErro Err.Description

End Function

Public Function IniciarTransacao() As Boolean
On Error GoTo skdjsk
Set_MensagemErro ""
cnConexao.BeginTrans

cnConexao.IsolationLevel = adXactReadUncommitted

IniciarTransacao = True


Exit Function
skdjsk:
Set_MensagemErro Err.Description
End Function


Public Function DesfazerTransacao() As Boolean
On Error GoTo skdjsk
Set_MensagemErro ""
cnConexao.RollbackTrans

DesfazerTransacao = True


Exit Function
skdjsk:
Set_MensagemErro Err.Description
End Function
Public Function ConfirmarTransacao() As Boolean
On Error GoTo skdjsk
Set_MensagemErro ""
cnConexao.CommitTrans

ConfirmarTransacao = True


Exit Function
skdjsk:
Set_MensagemErro Err.Description
End Function


Public Function ErrosTransacao() As Boolean
On Error GoTo skdjsk
Set_MensagemErro ""

ErrosTransacao = IIf(cnConexao.Errors.Count > 0, True, False)

Exit Function
skdjsk:
Set_MensagemErro Err.Description
End Function


Public Function VerificarConexao() As Boolean
On Error GoTo skdjskj

If cnConexao.State = adStateOpen Then
   cnConexao.Close
End If

cnConexao.Open cStringConexao

VerificarConexao = True

Exit Function
skdjskj:
Set_MensagemErro Err.Description
End Function
