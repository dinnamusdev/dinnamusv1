VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FilaEnvio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Function ColocarNaFila(fila As FilaEnvioArquivo) As Double
On Error GoTo skdjskdjsk


If getDao.IniciarTransaction Then
   Dim nIdArquvo As Double
   nIdArquvo = ColocarNaFila_Acao(fila)
   
   If nIdArquvo > 0 Then
     If getDao.GravarTransacao Then
        ColocarNaFila = nIdArquvo
     End If
   Else
     getDao.DefazerTransacao
   End If
End If


Exit Function
skdjskdjsk:
MsgBox Err.Description

End Function
Private Function ColocarNaFila_Acao(fila As FilaEnvioArquivo) As Double
On Error GoTo skdjskdjsk
Dim nID As Double
Dim nOrdem  As Double
Dim rstTmp As New ADODB.Recordset
Dim nIdArquivo As Double

If getDao.GerarResultSet("select 1 from Transmissor_Enviar_Arquivos where idregistro=" & fila.IDRegistro & " and nomemodulo='" & fila.NomeModulo & "'").RecordCount > 0 Then
   MsgBox "A " & fila.NomeModulo & " id: " & fila.IDRegistro & " já foi colocado na fila. Envio não autorizado", vbExclamation
   Exit Function
End If

nIdArquivo = getDao.GerarNovoCodigoTabela(getDao.GetObjetoConexao, "Transmissor_Enviar_Arquivos")

nOrdem = getDao.GerarResultSet("select isnull(max(ordem),0) +1 ordem from Transmissor_Enviar_arquivos").Fields("ordem").Value

Dim cSQL As String
cSQL = "INSERT INTO Transmissor_Enviar_Arquivos " & _
        "(id, Data, NomeModulo, IDRegistro, NomeArquivo,ordem,loja) values (" & nIdArquivo & ", '" & Format(fila.Data, "mm/dd/yy hh:MM:ss") & "', '" & fila.NomeModulo & "', " & fila.IDRegistro & ", '" & fila.NomeArquvo & "'," & nOrdem & "," & fila.Loja & ")"
        

If getDao.ExecutaSQL(cSQL) Then
    Set rstTmp = getDao.Gerar_ResultSet_Editaval("select * from Transmissor_Enviar_Arquivos where id=" & nIdArquivo, adOpenStatic, adLockBatchOptimistic)
    FileToBlob rstTmp!arquivo, fila.NomeArquvo
    rstTmp.UpdateBatch adAffectAllChapters
    Dim nIdArqTransmitir As Double
    For i = 1 To fila.cl_FilaEnvioTransmitir.Count
        nIdArqTransmitir = getDao.GerarNovoCodigoTabela(getDao.GetObjetoConexao, "Transmissor_Enviar_Arquivos_Transmitir")
        
        cSQL = "INSERT INTO Transmissor_Enviar_Arquivos_Transmitir " & _
                    "(id, IdArquivo, DataHoraEnviar, LojaDestino, Email)" & _
                      "VALUES (" & nIdArqTransmitir & ", " & nIdArquivo & "," & _
                      IIf(fila.cl_FilaEnvioTransmitir(i).DataHoraEnviar = "01/01/01", "null", "'" & Format(fila.cl_FilaEnvioTransmitir(i).DataHoraEnviar, "mm/dd/yy hh:mm:ss") & "'") & ", " & _
                      fila.cl_FilaEnvioTransmitir(i).LojaDestino & ", '" & fila.cl_FilaEnvioTransmitir(i).Email & "') "
               
        If Not getDao.ExecutaSQL(cSQL) Then Exit Function
    Next
    ColocarNaFila_Acao = nIdArquivo
End If

Exit Function
skdjskdjsk:
MsgBox Err.Description
End Function




