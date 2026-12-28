VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "GerarXML"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Public Function GerarArquivosXML(cLocal As String, nLoja As Integer) As Boolean
On Error GoTo skdjskdj

GerarArquivosXML = GerarArquivos(cLocal, nLoja)

Exit Function
skdjskdj:
MsgBox Err.Description

End Function

Public Function GerarArquivoXML_NotaFiscal(nCodigoIDENFe As Double, cLocal As String, cChaveAcesso As String) As String
On Error GoTo skdjskdj
Dim VersaoDoLayout As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select versaodolayout from nfe_ide where codigonfe=" & nCodigoIDENFe)

If rstTmp.RecordCount > 0 Then
    VersaoDoLayout = rstTmp.Fields("versaodolayout").Value
End If

If Trim(VersaoDoLayout) = "2.00" Then
 
  GerarArquivoXML_NotaFiscal = NFe_GerarArquivoNota(nCodigoIDENFe, cNomeLayout_NFE, cLocal, cChaveAcesso)
ElseIf Trim(VersaoDoLayout) = "3.10" Then
   GerarArquivoXML_NotaFiscal = NFe_GerarArquivoNota(nCodigoIDENFe, cNomeLayout_NFE_310, cLocal, cChaveAcesso)
Else
   GerarArquivoXML_NotaFiscal = NFe_GerarArquivoNota(nCodigoIDENFe, cNomeLayout_NFE_400, cLocal, cChaveAcesso)

End If


Exit Function
skdjskdj:
MsgBox Err.Description
End Function

Public Sub Class_Initialize()
On Error GoTo skdjskdj

If Not CNX_Iniciar() Then
   MsgBox "Não foi possivel iniciar a conexão", vbExclamation
End If

Exit Sub
skdjskdj:
MsgBox Err.Description

End Sub
Public Sub Finalize()
On Error GoTo skdjskdj

dDao.FechaConexaoUniversal , True

Exit Sub
skdjskdj:
MsgBox Err.Description

End Sub

Public Function GerarArquivoXML_CancelamentoNotaFiscal(nCodigoIDENFe As Double, cLocal As String, cChaveAcesso As String) As String
On Error GoTo skdjskdj

GerarArquivoXML_CancelamentoNotaFiscal = NFe_GerarArquivoCancelamento(nCodigoIDENFe, cNomeLayout_CancNFE_Evento, cLocal, cChaveAcesso)

Exit Function
skdjskdj:
MsgBox Err.Description
End Function


Public Function GerarArquivoXML_CCe_NotaFiscal(nCodigoCCe As Double, cLocal As String, cChaveAcesso As String) As String
On Error GoTo skdjskdj

GerarArquivoXML_CCe_NotaFiscal = NFe_GerarArquivoCartaCorrecao(nCodigoCCe, cNomeLayout_CartaCorrecao, cLocal, cChaveAcesso)

Exit Function
skdjskdj:
MsgBox Err.Description
End Function



