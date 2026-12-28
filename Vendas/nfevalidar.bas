Attribute VB_Name = "Module2"
Private DLLNFe As EnvioRecebimento
Private DLLConf As ConfiguracaoApp
Private test As AssinaturaDigital
Public Function NFE_AtualizarProtocolo2(cProtocolo As String) As Boolean
On Error GoTo skdjsk

Dim cConteudoNovoArquivo As String
Dim cArquivoParametros As String
Dim cNomeArquivo As String
Dim cNomeNovoArquivo As String
Dim cLinha As String
Dim nIdNovoArquivo As Integer
Dim nArquivoLivre As Integer

cNomeArquivo = CurDir & "\ACBrDANFe.ini"
cNomeNovoArquivo = CurDir & "\ACBrDANFe.ini.bk"

cLinha = ""

nIdNovoArquivo = CriarArquivo(cNomeNovoArquivo)

nArquivoLivre = FreeFile

Open cNomeArquivo For Input As #nArquivoLivre

While Not EOF(nArquivoLivre)
      
      Line Input #nArquivoLivre, cLinha
      
      If Len(Trim(cLinha)) > 0 Then
        If UCase(Trim(cLinha)) Like UCase("*ProtocoloNFe*") Then
           cLinha = "ProtocoloNFe                   = " & cProtocolo
        End If
      End If
      If GravaLinhaNoArquivo(nIdNovoArquivo, cLinha & vbCrLf) = 0 Then
         Exit Function
      End If
Wend

Close #nIdNovoArquivo

Close #nArquivoLivre

FileCopy cNomeNovoArquivo, cNomeArquivo

GravaArquivoComConteudo cNomeArquivo, cArquivoParametros

NFE_AtualizarProtocolo2 = True


Exit Function
skdjsk:
MsgBox Err.Description
Resume Next

End Function

Public Function NFE_AtualizarPathPDF(Caminho As String) As Boolean
On Error GoTo skdjsk

Dim cConteudoNovoArquivo As String
Dim cArquivoParametros As String
Dim cNomeArquivo As String
Dim cNomeNovoArquivo As String
Dim cLinha As String
Dim nIdNovoArquivo As Integer
Dim nArquivoLivre As Integer

cNomeArquivo = CurDir & "\ACBrDANFe.ini"
cNomeNovoArquivo = CurDir & "\ACBrDANFe.ini.bk"

cLinha = ""

nIdNovoArquivo = CriarArquivo(cNomeNovoArquivo)

nArquivoLivre = FreeFile

Open cNomeArquivo For Input As #nArquivoLivre

While Not EOF(nArquivoLivre)
      
      Line Input #nArquivoLivre, cLinha
      
      If Len(Trim(cLinha)) > 0 Then
        If UCase(Trim(cLinha)) Like UCase("*PathPdf*") Then
           cLinha = "PathPdf                   = " & Caminho
        End If
      End If
      If GravaLinhaNoArquivo(nIdNovoArquivo, cLinha & vbCrLf) = 0 Then
         Exit Function
      End If
Wend

Close #nIdNovoArquivo

Close #nArquivoLivre

FileCopy cNomeNovoArquivo, cNomeArquivo

GravaArquivoComConteudo cNomeArquivo, cArquivoParametros

NFE_AtualizarPathPDF = True


Exit Function
skdjsk:
MsgBox Err.Description
Resume Next

End Function


Public Function NFE_AtualizarProtocolo(cProtocolo As String) As Boolean
On Error GoTo skdjsk

Dim cConteudoNovoArquivo As String
Dim cArquivoParametros As String
Dim cNomeArquivo As String
Dim cNomeNovoArquivo As String
Dim cLinha As String
Dim nIdNovoArquivo As Integer
Dim nArquivoLivre As Integer

cNomeArquivo = CurDir & "\acbrDanfe.ini"
cNomeNovoArquivo = CurDir & "\acbrDanfe.bk"

cLinha = ""

nIdNovoArquivo = CriarArquivo(cNomeNovoArquivo)

nArquivoLivre = FreeFile

Open cNomeArquivo For Input As #nArquivoLivre

While Not EOF(nArquivoLivre)
      
      Line Input #nArquivoLivre, cLinha
      
      If Len(Trim(cLinha)) > 0 Then
        If UCase(Trim(cLinha)) Like UCase("*ProtocoloNFe*") Then
           cLinha = "ProtocoloNFe                   = " & cProtocolo
        End If
      End If
      If GravaLinhaNoArquivo(nIdNovoArquivo, cLinha & vbCrLf) = 0 Then
         Exit Function
      End If
Wend

Close #nIdNovoArquivo

Close #nArquivoLivre

FileCopy cNomeNovoArquivo, cNomeArquivo

GravaArquivoComConteudo cNomeArquivo, cArquivoParametros

NFE_AtualizarProtocolo = True


Exit Function
skdjsk:
MsgBox Err.Description
Resume Next

End Function
Public Function NFE_Cancelar(nCodigoNfe As Double, cMotivoCancalamento As String, cLocal As String, cChaveDeAcesso As String, cTipoAmb As String, versao As String) As Boolean
On Error GoTo sdjskj
Dim cRetornoCancelamento As String
Set DLLNFe = New EnvioRecebimento
Set DLLConf = New ConfiguracaoApp

DLLConf.setDadosDaAplicacao CurDir, "PA", 15, cTipoAmb

If Not NFE_Cancelar_Acao(nCodigoNfe, cMotivoCancalamento) Then
    MsgBox "Não foi possível gerar o arquivo xml de cancelamento", vbExclamation
    Exit Function
Else
    Dim cNomeArquivoCancelamento As String
    
    cNomeArquivoCancelamento = nfeDinnamus.GerarArquivoXML_CancelamentoNotaFiscal(CDbl(nCodigoNfe), cLocal, cChaveDeAcesso)
    Dim cNomeArquivoNFECopia As String
    
    cNomeArquivoNFECopia = Dir(Replace(cNomeArquivoCancelamento, "ped-can", "nfe"))
    
    FileCopy CurDir & "\infe\temp\" & cNomeArquivoNFECopia, CurDir & "\infe\XmlAssinado\" & cNomeArquivoNFECopia
        
    If Len(Trim(cNomeArquivoCancelamento)) < cChaveDeAcesso Then
       Exit Function
    Else
    
       If Trim(versao) = "3.10" Then
         cRetornoCancelamento = DLLNFe.EnviarNFeCancelamentoPorEvento(cNomeArquivoCancelamento)
       ElseIf Trim(versao) = "4.00" Then
         cRetornoCancelamento = DLLNFe.EnviarNFeCancelamentoPorEvento400(cNomeArquivoCancelamento)
       
       End If
       Dim arRetorno As Variant
       arRetorno = Split(cRetornoCancelamento, "|")
       If UBound(arRetorno) > 0 Then
          If arRetorno(0) <> "135" Then
             MsgBox arRetorno(1), vbExclamation, "Cancelamento Não autorizado"
          Else
             NFE_Cancelar = NFE_Cancelar_GravarDadosCancelamento(nCodigoNfe, CStr(arRetorno(2)), CDate(Replace(Left(arRetorno(3), 19), "T", " ")))
          End If
       End If
    End If
End If
    
Exit Function
sdjskj:
MsgBox Err.Description

Resume Next
End Function
Public Function NFE_Cancelar_GravarDadosCartaCorrecao(nCodigoIDCCe As Double, cProtocoloCancelamento As String, dDataCancelamento As Date) As Boolean
On Error GoTo sdjskj

Dim cSQL As String

cSQL = "update nfe_cartacorrecao set Protocolo='" & cProtocoloCancelamento & "',DataRec='" & Format(dDataCancelamento, "mm/dd/yy hh:mm:ss") & "' where id=" & nCodigoIDCCe


If getDaoNFE.ExecutaSQL(cSQL) Then
    NFE_Cancelar_GravarDadosCartaCorrecao = getDaoNFE.GravarTransacao
End If


Exit Function
sdjskj:
MsgBox Err.Description

End Function


Private Function NFE_Cancelar_GravarDadosCancelamento(nCodigoNfe As Double, cProtocoloCancelamento As String, dDataCancelamento As Date) As Boolean
On Error GoTo sdjskj

Dim cSQL As String

cSQL = "update nfe_cancelamento set ProtocoloDeCancelamento='" & cProtocoloCancelamento & "',DataCancelamento='" & Format(dDataCancelamento, "mm/dd/yy hh:mm:ss") & "' where codigonfe=" & nCodigoNfe

NFE_Cancelar_GravarDadosCancelamento = getDaoNFE.ExecutaSQL(cSQL)


Exit Function
sdjskj:
MsgBox Err.Description

End Function
Private Function NFE_Cancelar_Acao(nCodigoNfe As Double, cMotivoCancelamento As String) As Boolean
On Error GoTo sdjskj
Dim cSQL As String
Dim rstDadosNFe As New ADODB.Recordset

Set rstDadosNFe = getDaoNFE.GerarResultSet("select * from nfe_ide where codigonfe=" & nCodigoNfe)
With rstDadosNFe
     If .AbsolutePosition > 0 Then
            If getDaoNFE.GerarResultSet("select 1 from nfe_cancelamento where codigonfe=" & nCodigoNfe).RecordCount > 0 Then
               If Not getDaoNFE.ExecutaSQL("delete from nfe_cancelamento where codigonfe=" & nCodigoNfe) Then Exit Function
            End If
             cSQL = "INSERT INTO NFE_Cancelamento " & _
            "(idNFeCanc, CodigoNFe, tpAmb, xServ, chNFe, nProt, xJust) " & _
            "VALUES     (" & _
            GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_Cancelamento") & "," & _
            nCodigoNfe & "," & _
            rstDadosNFe.Fields("TipoAmbiente").Value & "," & _
            "'CANCELAR'," & _
            "'" & Replace(UCase(rstDadosNFe.Fields("ChaveDeAcesso").Value), "NFE", "") & "'," & _
            "'" & rstDadosNFe.Fields("Protocolo").Value & "'," & _
            "'" & cMotivoCancelamento & "')"
                        
            NFE_Cancelar_Acao = getDaoNFE.ExecutaSQL(cSQL)
            If NFE_Cancelar_Acao Then
               getDaoNFE.GravarTransacao
            Else
               getDaoNFE.DefazerTransacao
            End If
            
            
        End If
End With

Exit Function
sdjskj:
MsgBox Err.Description
End Function
Public Function NFE_AtualizarSituacaoNFe(nCodigoNfe As Double, cStatus As String) As Boolean
On Error GoTo fkjsdksj

Dim vrValores As Variant

vrValores = Split(cStatus, vbLf)

Dim cProtocolo As String
Dim cMensagem As String
Dim cDataRec As Date
Dim cDataRecebimento As String
cProtocolo = Trim(Replace(vrValores(1), "Protocolo:", ""))
cDataRecebimento = Trim(Replace(Replace(vrValores(2), "Data:", ""), "T", " "))
cMensagem = Trim(Replace(vrValores(3), "Motivo:", ""))
 
If getDaoNFE.ExecutaSQL("update nfe_ide set protocolo='" & cProtocolo & "',datarec='" & cDataRecebimento & "',mensagem='" & cMensagem & "' where codigonfe=" & nCodigoNfe) Then
   getDaoNFE.GravarTransacao
   NFE_AtualizarSituacaoNFe = True
Else
   getDaoNFE.DefazerTransacao
End If
Exit Function
fkjsdksj:
MsgBox Err.Description
End Function
Public Function NFE_Consultar(cChaveDeAcesso As String, cTipoAmb As String) As String
On Error GoTo sdjskj
Dim cRetorno As String

Set DLLNFe = New EnvioRecebimento

Set DLLConf = New ConfiguracaoApp

DLLConf.setDadosDaAplicacao CurDir, "PA", 15, cTipoAmb

cRetorno = DLLNFe.consultar(cChaveDeAcesso)

NFE_Consultar = cRetorno


Exit Function
sdjskj:
MsgBox Err.Description

End Function

Public Function NFE_GravarXML(dDaoXML As DAO_DinnamuS.conexao, nCodigoNfe As Double, cNomeArquivoXML As String) As Boolean
On Error GoTo sdjskj

Dim rstTmp As New ADODB.Recordset
'Dim dDaoGravaXML As New DAO_DinnamuS.conexao

'dDaoGravaXML.AbrirConexaoUniversal True

If dDaoXML.GerarResultSet("select 1 from NFE_XmlTransmitidos where codigonfe_ide=" & nCodigoNfe).RecordCount > 0 Then
   dDaoXML.ExecutaSQL "delete from NFE_XmlTransmitidos where codigonfe_ide=" & nCodigoNfe
End If

Set rstTmp = dDaoXML.Gerar_ResultSet_Editaval("select * from NFE_XmlTransmitidos where CodigoNFe_IDe=" & nCodigoNfe, adOpenStatic, adLockBatchOptimistic)

'dDaoGravaXML.IniciarTransaction

With rstTmp
    .AddNew
    .Fields("id").Value = GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_XmlTransmitidos")
    .Fields("CodigoNFe_IDe").Value = nCodigoNfe
    FileToBlob !XML, cNomeArquivoXML
    
    .UpdateBatch adAffectAllChapters
    
End With

'dDaoGravaXML.GravarTransacao

'dDaoGravaXML.FechaConexaoUniversal , True

NFE_GravarXML = True
Exit Function
sdjskj:

'dDaoGravaXML.DefazerTransacao

MsgBox Err.Description

End Function
Public Function NFE_BaixarXML()
On Error GoTo sdjskj
Dim cCNPJ As String
Dim cPastaDownload As String
cPastaDownload = CurDir & "\infe\XmlEntradas\LOJA" & Form1.lojaAtual.Recordset.Fields("CODIGO") & "\" & Year(date) & "\" & Month(date)

Set DLLNFe = New EnvioRecebimento
Set DLLConf = New ConfiguracaoApp
'DLLNFe.setaPastaExecutavel CurDir

DLLConf.setDadosDaAplicacao CurDir, "PA", 15, "1"
Dim cTitulo As String
Dim CNPJ As String

cCNPJ = DeixarSomenteNumero(Form1.lojaAtual.Recordset.Fields("cnpj").Value)

cTitulo = Month(date) & "/" & Year(date)

DLLNFe.BaixarXML cCNPJ, cPastaDownload, cTitulo

Exit Function
sdjskj:
MsgBox Err.Description
 
End Function
Public Function NFE_Enviar(nCodigoNfe As Double, cArquivo As String, assinado As Integer, cTipoAmb As String, ByRef cProtocolo As String, versao As String) As Boolean
On Error GoTo sdjskj
Dim cRetorno As Variant
    
Set DLLNFe = New EnvioRecebimento
Set DLLConf = New ConfiguracaoApp
'DLLNFe.setaPastaExecutavel CurDir

DLLConf.setDadosDaAplicacao CurDir, "PA", 15, cTipoAmb
If versao = "2.00" Then
    cRetorno = DLLNFe.Enviar(cArquivo, assinado)
ElseIf versao = "3.10" Then
    cRetorno = DLLNFe.Enviar310(cArquivo, assinado)
    
ElseIf versao = "4.00" Then
  cRetorno = DLLNFe.Enviar400(cArquivo, assinado)
End If
If Len(Trim(cRetorno)) > 0 Then

    cRetorno = Split(cRetorno, "|")
    
    If UBound(cRetorno) > 0 Then
        If (Int(cRetorno(0)) = 100 Or Int(cRetorno(0)) = 0) Then
            
            'cRetorno(1)=Protocolo cRetorno(2)=Chave cRetorno(3)=Datarec cRetorno(4)=Mensagem
            MsgBox "Dados do Retorno Sefaz " & vbCrLf & vbCrLf & "Protocolo : " & cRetorno(1) & vbCrLf & "Mensagem : " & cRetorno(4) & vbCrLf & "Data Rec:" & cRetorno(3)
            
            NFE_GravarDadosProtocolo nCodigoNfe, CStr(cRetorno(1)), CDate(Replace(Replace(cRetorno(3), "T", " "), "-03:00", "")), CStr(cRetorno(4))
            
            NFE_AtualizarProtocolo CStr(cRetorno(1))
            
            cProtocolo = CStr(cRetorno(1))
            'Call DLLConf.ImpressaoDANFE
            If frmNotaFiscalEletronica.bTrxAberta Then
               getDaoNFE.GravarTransacao
            End If
            
            ProcessarEstoqueFilial nCodigoNfe, Form1.lojaAtual.Recordset!Codigo, 2 ' saida por venda
             
            MsgBox "Nota Fiscal Enviada Com Sucesso!!!", vbInformation
            
            NFE_ImprimirDanfe CurDir & "\infe\XmlTransmitidos\" & Dir(cArquivo), CStr(cRetorno(1))
            
            NFE_Enviar = True
        Else
            If LCase(cRetorno(1)) Like "*deneg*" Then
               getDaoNFE.ExecutaSQL "update nfe_ide set SignatureValue='denegado' where codigonfe=" & nCodigoNfe
               frmNotaFiscalEletronica.lblDEnegada.Visible = True
            End If
            MsgBox cRetorno(1), vbExclamation, "ERP Integração"
        End If
    End If
    

End If
Exit Function
sdjskj:
MsgBox Err.Description
 
End Function
Function ProcessarEstoqueFilial(nCodigoNfe As Double, nLoja As Integer, codMov As Integer)
On Error GoTo skdjskj

Dim CodigoVenda As Double
Dim cmd As New ADODB.Command

CodigoVenda = getDao().GerarResultSet("select numeronotasistema from nfe_ide where codigonfe=" & nCodigoNfe).Fields("numeronotasistema").Value

If getDao().GerarResultSet("select * from filial where rateio=1 and preferencialmente=1 and codigoloja=" & nLoja).RecordCount > 0 Then

    cmd.ActiveConnection = getDao().GetObjetoConexao
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "ProcessarEstoque"
    cmd.Parameters.Append cmd.CreateParameter("codigovenda", adBigInt, adParamInput, , CodigoVenda)
    cmd.Parameters.Append cmd.CreateParameter("codmov", adInteger, adParamInput, , codMov)
    cmd.Execute

End If


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function NFE_ImprimirDanfe(cArquivo As String, cProtocolo As String) As Boolean
On Error GoTo sdjskj

Shell "iDanfe.exe " & cArquivo & " " & cProtocolo

NFE_ImprimirDanfe = True

Exit Function
sdjskj:
MsgBox Err.Description

End Function

Public Function NFE_ConsultarDadosNFE(nCodigoNfe As Double) As ADODB.Recordset
On Error GoTo kjfdkjk


Set NFE_ConsultarDadosNFE = getDaoNFE.GerarResultSet("select * from nfe_ide where codigonfe=" & nCodigoNfe)

Exit Function
kjfdkjk:
MsgBox Err.Description
End Function


Public Function NFE_ExcluirNFE(nCodigoNfe As Double, nCodigoNota As Double) As Boolean
On Error GoTo kjfdkjk

If getDaoNFE.ExecutaSQL("delete from nfe_ide where codigonfe=" & nCodigoNfe) Then
    If getDao.GerarResultSet("select 1 from dadosorc where recebido='G' and codigo=" & nCodigoNota).RecordCount > 0 Then
       If Not getDao.ExecutaSQL("delete dadosorc where recebido='G' and codigovenda is null and codigo=" & nCodigoNota) Then
          getDaoNFE.DefazerTransacao
          Exit Function
       End If
    End If
    getDaoNFE.GravarTransacao
    NFE_ExcluirNFE = True
Else
    getDaoNFE.DefazerTransacao
End If

Exit Function
kjfdkjk:
MsgBox Err.Description
End Function


Function testexml()
Dim TESTE As New iNFeDll.NFE
Debug.Print TESTE.GeraXMLCancelamento("1234", "1", "56789", "MOTIVO")


End Function

Function NFE_EnviarCartaCorrecao(nIdCCe As Double, cArquivo As String, versao As String) As String
On Error GoTo skdjskjd
Dim cRetornoCartaCorrecao As String
Set DLLNFe = New EnvioRecebimento
Set DLLConf = New ConfiguracaoApp

DLLConf.setDadosDaAplicacao CurDir, "PA", 15, cTipoAmb

If versao = "3.10" Then
    cRetornoCartaCorrecao = DLLNFe.EnviarNFeCartaDeCorrecao(cArquivo)
ElseIf versao = "4.00" Then
    cRetornoCartaCorrecao = DLLNFe.EnviarNFeCartaDeCorrecao400(cArquivo)
End If

NFE_EnviarCartaCorrecao = cRetornoCartaCorrecao

Exit Function
skdjskjd:
MsgBox Err.Description
End Function

Function NFE_CartaCorrecao_GravarRetorno() As Boolean

End Function
