Attribute VB_Name = "Module5"
Public Const cNomeLayout_NFE As String = "leiauteNFE_v2.00"
Public Const cNomeLayout_NFE_310 As String = "leiauteNFE_v3.10"
Public Const cNomeLayout_CancNFE As String = "cancNFe_v2.00.xsd"
Public Const cNomeLayout_CancNFE_Evento As String = "envEventoCancNFe_v1.00.xsd"
Public Const cNomeLayout_CartaCorrecao As String = "envCCe_v9.99.xsd"
Public Const cNomeLayout_NFE_400 As String = "leiauteNFE_v4.00"

Function NFe_GerarArquivoNota(nCodigoNotaNFE As Double, cNomeSchema As String, cLocal As String, cChaveDeAcesso As String) As String
On Error GoTo asjdksa
Dim rstDadosLayout As New ADODB.Recordset
Dim cNomeArquivo As String
Dim cConteudoArquivoXML As String
cNomeArquivo = "NFe.xml"

Set rstDadosLayout = ListarDadosSchema(cNomeSchema)
 
With rstDadosLayout
     If .AbsolutePosition > 0 Then
         
         'MsgBox cLocal & "\" & cChaveDeAcesso & "-nfe.xml"
         Dim cNomeArquivoNFE As String
         
         cNomeArquivoNFE = cLocal & "\" & cChaveDeAcesso & "-nfe.xml"
         
         
         If Len(Trim(Dir(cNomeArquivoNFE))) > 0 Then
            Kill cNomeArquivoNFE
         End If
         
         cConteudoArquivoXML = NFe_GerarArquivoNota_Acao(cNomeSchema, .Fields("IdLayOut").Value, nCodigoNotaNFE)
         If Len(Trim(cConteudoArquivoXML)) > 0 Then
            'cNomeArquivo = cLocal & "\NFe-" & Format(Date, "yyyymmdd") & "-" & Format(Time, "hhmm") & "-" & nCodigoNotaNFE & ".xml"
            cNomeArquivo = cNomeArquivoNFE
            
            If Not GravaArquivoComConteudo(cNomeArquivo, cConteudoArquivoXML) Then Exit Function
            
         End If
     End If
End With

NFe_GerarArquivoNota = cNomeArquivo

Exit Function
asjdksa:
MsgBox Err.Description

End Function

Function NFe_GerarArquivoNota_Acao(cNomeSchema As String, nCodigoLayOut As Integer, nCodigoNotaNFE As Double) As String
On Error GoTo asjdksa
Dim cConteudoArquivo As String
Dim rstDadosSchema As ADODB.Recordset
Dim clDados As New Collection

Set clDados = GravarArquivoXML_MontarQuerys(nCodigoLayOut, "CodigoNFE", nCodigoNotaNFE)

If clDados.Count > 0 Then
   Set rstDadosSchema = ListarSchema(cNomeSchema)
   If rstDadosSchema.RecordCount > 0 Then
      frmProgresso.Show
      cConteudoArquivo = ProcessarArquivoXML_TagXML(cNomeSchema) & ProcessarArquivoXML(cNomeSchema, clDados, rstDadosSchema)
      Unload frmProgresso

   End If
End If

NFe_GerarArquivoNota_Acao = cConteudoArquivo

Exit Function
asjdksa:
MsgBox Err.Description

End Function



Function NFe_GerarArquivoCancelamento(nCodigoNotaNFE As Double, cNomeSchema As String, cLocal As String, cChaveDeAcesso As String) As String
On Error GoTo asjdksa
Dim rstDadosLayout As New ADODB.Recordset
Dim cNomeArquivo As String
Dim cConteudoArquivoXML As String
cNomeArquivo = "NFe.xml"

Set rstDadosLayout = ListarDadosSchema(cNomeSchema)
 
With rstDadosLayout
     If .AbsolutePosition > 0 Then
         Dim cNomeArquivoCancelamento As String
         cNomeArquivoCancelamento = Replace(cLocal & "\" & cChaveDeAcesso & "-ped-can.xml", "\\", "\")
         
         If Len(Trim(Dir(cNomeArquivoCancelamento))) > 0 Then
            Kill cNomeArquivoCancelamento 'cLocal & "\" & cChaveDeAcesso & "-ped-can.xml"
         End If
         
         cConteudoArquivoXML = NFe_GerarArquivoNota_Acao(cNomeSchema, .Fields("IdLayOut").Value, nCodigoNotaNFE)
         If Len(Trim(cConteudoArquivoXML)) > 0 Then
            'cNomeArquivo = cLocal & "\NFe-" & Format(Date, "yyyymmdd") & "-" & Format(Time, "hhmm") & "-" & nCodigoNotaNFE & ".xml"
            cNomeArquivo = cNomeArquivoCancelamento 'cLocal & "\" & cChaveDeAcesso & "-ped-can.xml"
            
            If Not GravaArquivoComConteudo(cNomeArquivo, cConteudoArquivoXML) Then Exit Function
         End If
     End If
End With

NFe_GerarArquivoCancelamento = cNomeArquivo

Exit Function
asjdksa:
MsgBox Err.Description & " - NFe_GerarArquivoCancelamento"

End Function

Function NFe_GerarArquivoCartaCorrecao(nCodigoNotaNFE As Double, cNomeSchema As String, cLocal As String, cChaveDeAcesso As String) As String
On Error GoTo asjdksa
Dim rstDadosLayout As New ADODB.Recordset
Dim cNomeArquivo As String
Dim cConteudoArquivoXML As String
cNomeArquivo = "NFe.xml"

Set rstDadosLayout = ListarDadosSchema(cNomeSchema)
 
With rstDadosLayout
     If .AbsolutePosition > 0 Then
         Dim cNomeArquivoCartaCorrecao As String
         cNomeArquivoCartaCorrecao = Replace(cLocal & "\" & cChaveDeAcesso & "-carta-correcao.xml", "\\", "\")
         
         If Len(Trim(Dir(cNomeArquivoCartaCorrecao))) > 0 Then
            Kill cNomeArquivoCartaCorrecao 'cLocal & "\" & cChaveDeAcesso & "-ped-can.xml"
         End If
         
         cConteudoArquivoXML = NFe_GerarArquivoNota_Acao(cNomeSchema, .Fields("IdLayOut").Value, nCodigoNotaNFE)
         If Len(Trim(cConteudoArquivoXML)) > 0 Then
            'cNomeArquivo = cLocal & "\NFe-" & Format(Date, "yyyymmdd") & "-" & Format(Time, "hhmm") & "-" & nCodigoNotaNFE & ".xml"
            cNomeArquivo = cNomeArquivoCartaCorrecao 'cLocal & "\" & cChaveDeAcesso & "-ped-can.xml"
            
            If Not GravaArquivoComConteudo(cNomeArquivo, cConteudoArquivoXML) Then Exit Function
            
         End If
     End If
End With

NFe_GerarArquivoCartaCorrecao = cNomeArquivo

Exit Function
asjdksa:
MsgBox Err.Description & " - NFe_GerarArquivoCartaCorrecao"

End Function

