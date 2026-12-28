VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Ctrl_Concorrencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private dDaoNotaEmEdicao As New DAO_DinnamuS.Conexao
Public Function Concorrencia_IniciarConexao() As Boolean
On Error GoTo DKFJDKJ

If Not dDaoNotaEmEdicao.InicializaConexao("FILE NAME=CNXDINNAMUS.CNX", True) Then Exit Function

If dDaoNotaEmEdicao.GetObjetoConexao.State <> adStateOpen Then
   dDaoNotaEmEdicao.AbrirConexaoUniversal True
End If

Concorrencia_IniciarConexao = True

Exit Function
DKFJDKJ:
MsgBox Err.Description

End Function

Public Function Concorrencia_BloquearNota(nCodigoNota As Double, Optional bNaoAbrirTransacao As Boolean) As Boolean
On Error GoTo fdkfldkl

Dim cNomeComputador As String
Dim cStringConsulta As String
cNomeComputador = cGetComputerName
cNomeComputador = IIf(Asc(Right(cNomeComputador, 1)) = 0, Left(cNomeComputador, Len(cNomeComputador) - 1), cNomeComputador)

'If Not Concorrencia_IniciarConexao() Then Exit Function

If Not bNaoAbrirTransacao Then
   dDaoNotaEmEdicao.GetObjetoConexao.IsolationLevel = adXactSerializable
   dDaoNotaEmEdicao.IniciarTransaction
End If
If dDaoNotaEmEdicao.GerarResultSet("select * from NotaEmEdicao with (nolock) where CodigoNota=" & nCodigoNota).RecordCount = 0 Then
   cStringConsulta = "insert into NotaEmEdicao(CodigoNota,host,DataUltimoAcesso) values (" & nCodigoNota & ",'" & cNomeComputador & "','" & Format(Date, "mm/dd/yy") & " " & Time & "')"
   Concorrencia_BloquearNota = dDaoNotaEmEdicao.ExecutaSQL(cStringConsulta)
Else
   Concorrencia_BloquearNota = False
End If

Exit Function
fdkfldkl:
MsgBox Err.Description

End Function
Public Function Concorrencia_Bloquear_VariasNotas(clNotas As Collection) As Boolean
On Error GoTo kjfdkfjkd


For i = 1 To clNotas.Count
    If Not Concorrencia_BloquearNota(clNotas(i), IIf(i = 1, True, False)) Then
       If i > 1 Then
          Concorrencia_LiberarNota
          Exit Function
       End If
    End If
Next


Exit Function
kjfdkfjkd:
MsgBox Err.Description
End Function
Public Function Concorrencia_LiberarNota() As Boolean
On Error GoTo fdkfldkl

Concorrencia_LiberarNota = dDaoNotaEmEdicao.DefazerTransacao()

Exit Function
fdkfldkl:
MsgBox Err.Description

End Function

Public Function Concorrencia_VerificarNotaBloqueada(nCodigoNota As Double) As String
On Error GoTo fdkfldkl
Dim rstTmp As ADODB.Recordset
Set rstTmp = dDaoNotaEmEdicao.GerarResultSet("select Host,DataUltimoAcesso from NotaEmEdicao with (nolock) where CodigoNota=" & nCodigoNota)
If rstTmp.RecordCount > 0 Then
   Concorrencia_VerificarNotaBloqueada = "NOTA BLOQUEADA NO MICRO : [ " & rstTmp!Host & " ] Desde : [" & rstTmp!DataUltimoAcesso & "]"
End If


Exit Function
fdkfldkl:
MsgBox Err.Description

End Function
Public Function Concorrencia_LiberarConexao() As Boolean
On Error GoTo fdkfldkl


Concorrencia_LiberarConexao = dDaoNotaEmEdicao.FechaConexaoUniversal


Exit Function
fdkfldkl:
MsgBox Err.Description

End Function

