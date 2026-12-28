VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Conexao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Public bConexaoOK As Boolean
Private bNaoMostrarMsgErro As Boolean
Const cTituloExcecao As String = "Registro de Exceção DETECTADA"
Private cnConexaoUniversal As New ADODB.Connection
Function ExecutaSQL(cStringSQL As String) As Boolean

On Error GoTo dskdjskdj

cnConexaoUniversal.Execute (cStringSQL)

ExecutaSQL = True

Exit Function

dskdjskdj:
MsgBox Err.Description & vbCrLf & "DAO_DinnamuS.ExecutaSQL" & vbCrLf & cStringSQL & String(3, vbCrLf) & cMensagemContateOSuporte, vbInformation, cTituloExcecao

End Function
 
Function GerarResultSet(cStringSQL As String) As ADODB.Recordset

On Error GoTo dskdjskdj

Set GerarResultSet = cnConexaoUniversal.Execute(cStringSQL)

Exit Function

dskdjskdj:
MsgBox Err.Description & vbCrLf & "DAO_DinnamuS.GerarResultSet" & vbCrLf & cStringSQL, vbInformation, cTituloExcecao

End Function
 
Public Function InicializaConexao(cStringConn As String, Optional bNaoGerenciarTransacao As Boolean, Optional nTempoTimeout As Integer, Optional bNaoExibirMsgErro As Boolean) As Boolean
On Error GoTo skdjskdks
 

If Not cnConexaoUniversal Is Nothing Then
   If cnConexaoUniversal.State = adStateClosed Then
      cnConexaoUniversal.CursorLocation = adUseClient
      If nTempoTimeout > 0 Then
         cnConexaoUniversal.ConnectionTimeout = nTempoTimeout
      End If
      cnConexaoUniversal.Open cStringConn
      cnConexaoUniversal.IsolationLevel = adXactReadCommitted
      
    If Not bNaoGerenciarTransacao Then
        cnConexaoUniversal.BeginTrans
      End If
   
   End If
   
   bConexaoOK = True
   
End If


InicializaConexao = True

Exit Function
skdjskdks:

If Not bNaoExibirMsgErro Then
   MsgBox Err.Description, vbInformation, cTituloExcecao
End If

End Function
Public Function MostrarMsgErro(bExibir As Boolean)
        bNaoExibirMsgErro = bExibir
End Function
Function TerminaConexao(Optional bForcaRollback As Boolean, Optional bNaoGerenciarTransacao As Boolean) As Boolean
On Error GoTo dfkjfkjd

Dim bEncontrouErros As Boolean

If Not cnConexaoUniversal Is Nothing Then
   If cnConexaoUniversal.State = adStateOpen Then
        With cnConexaoUniversal
             If Not bNaoGerenciarTransacao Then
                If .Errors.Count > 0 Or bForcaRollback Then
                   .RollbackTrans
                   bEncontrouErros = True
                Else
                   .CommitTrans
                End If
             End If
             .Close
        End With
        Set cnConexaoUniversal = Nothing
    End If
End If

If bEncontrouErros Then
   TerminaConexao = False
Else
   TerminaConexao = True
End If


bConexaoOK = False

Exit Function
dfkjfkjd:
MsgBox Err.Description, vbInformation, cTituloExcecao
bConexaoOK = False


End Function
Function AbrirConexaoUniversal(Optional bNaoGerenciarTransacao As Boolean, Optional nTempoTimeout As Integer, Optional bNaoExibirMsgErroDAO As Boolean) As Boolean
On Error GoTo dkfjdkjfk

If Not InicializaConexao("FILE NAME=cnxdinnamus.cnx", bNaoGerenciarTransacao, nTempoTimeout, bNaoExibirMsgErroDAO) Then Exit Function

bNaoMostrarMsgErro = bNaoExibirMsgErroDAO
AbrirConexaoUniversal = True
 
Exit Function
dkfjdkjfk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & String(4, vbCrLf) & "AbrirConexaoUniversal", vbInformation, cTituloExcecao


End Function

Function FechaConexaoUniversal(Optional bRetornoAcao As Boolean, Optional bNaoGerenciaTransacao As Boolean) As Boolean
On Error GoTo skdjskd


If Not TerminaConexao(Not bRetornoAcao, bNaoGerenciaTransacao) Then Exit Function

FechaConexaoUniversal = True


Exit Function
skdjskd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & String(4, vbCrLf) & "FechaConexaoUniversal", vbInformation, cTituloExcecao

End Function

Function IniciarTransaction() As Boolean
On Error GoTo sdkjskj

cnConexaoUniversal.BeginTrans

IniciarTransaction = True

Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Function GravarTransacao() As Boolean
On Error GoTo sdkjskj

cnConexaoUniversal.CommitTrans

GravarTransacao = True

Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Function DefazerTransacao() As Boolean
On Error GoTo sdkjskj

cnConexaoUniversal.RollbackTrans

DefazerTransacao = True

Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Function ErrosTransacao() As Boolean
On Error GoTo sdkjskj

If cnConexaoUniversal.Errors.Count > 0 Then ErrosTransacao = True

Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Function GetObjetoConexao() As ADODB.Connection
On Error GoTo kdjskdj

Set GetObjetoConexao = cnConexaoUniversal

Exit Function
kdjskdj:
MsgBox Err.Description

End Function

Function Gerar_ResultSet_Editaval(cStringSQL As String, nCursorType As CursorTypeEnum, nMode As LockTypeEnum) As Recordset
On Error GoTo dkfjdkfj
Dim rstTmp As New ADODB.Recordset

rstTmp.Open cStringSQL, cnConexaoUniversal, nCursorType, nMode

Set Gerar_ResultSet_Editaval = rstTmp

Exit Function
dkfjdkfj:
MsgBox Err.Description
Set Gerar_ResultSet_Editaval = Nothing

End Function

Function GerarNovoCodigoTabela(cStringCNX As String, cNomeTabela As String, Optional bTirarCodigoLoja As Boolean) As Long
On Error GoTo asdahsdjsah
Dim cnTmp As New ADODB.Connection
Dim cnCommand As New ADODB.Command

If cnTmp.State = adStateClosed Then
   cnTmp.Open cStringCNX
End If

With cnCommand
    Set .ActiveConnection = cnTmp
    .Parameters.Append .CreateParameter("@cNomeTabela", adVarChar, adParamInput, 100, cNomeTabela)
    .Parameters.Append .CreateParameter("@nValor", adBigInt, adParamOutput, 0)
    .CommandText = "NovoCodigoTabela"
    .CommandType = adCmdStoredProc
    .Execute
End With

If UCase(cNomeTabela) = "DADOSORC" Then
   Debug.Print "SEQUENCIA : " & vCodigoLoja & cnCommand.Parameters("@nValor").Value
End If

GerarNovoCodigoTabela = IIf(Not bTirarCodigoLoja, vCodigoLoja & IIf(Len(Trim(CStr(vCodigoLoja))) = 1, "0", ""), "") & cnCommand.Parameters("@nValor").Value

Exit Function
asdahsdjsah:
MsgBox Err.Description

End Function
