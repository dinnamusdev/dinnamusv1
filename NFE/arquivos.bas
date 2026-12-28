Attribute VB_Name = "Module2"
Dim rstSchemaCache As ADODB.Recordset
Public clColecaoTags As New Collection

Public Function GerarArquivos(cLocal As String, nLoja As Integer) As Boolean
On Error GoTo skdjsk

If IniciarUI() Then
  GerarArquivos = GerarArquivos_Acao(cLocal, nLoja)
End If

Unload frmProgresso

GerarArquivos = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Public Function IniciarUI() As Boolean
On Error GoTo skdjsk

frmProgresso.pbProgresso = 0
frmProgresso.lblStatus = ""
frmProgresso.Show

IniciarUI = True


Exit Function
skdjsk:
MsgBox Err.Description & "-IniciarUI"

End Function


Public Function GerarArquivos_Acao(cLocal As String, nLoja As Integer) As Boolean
On Error GoTo skdjsk
Dim clDados As New Collection
Dim rstDadosRegistos As New ADODB.Recordset
Dim rstDadosSchema As New ADODB.Recordset
Dim cNomeSchema As String
Dim rstSchema As New ADODB.Recordset
Dim rstTmpDadosQueryPrincipal As New ADODB.Recordset
Dim cNomeArquivo As String
Dim nId As Integer
Dim cNomeChavePrimaria As String
Dim cQuery As String
Dim cConteudoArquivoXML As String
Dim nTemRegistros As Integer

cNomeSchema = "emitentes_nfe_gratuito"

Set rstDadosSchema = ListarDadosSchema("")

If rstDadosSchema.RecordCount > 0 Then
   While Not rstDadosSchema.EOF
         
            cNomeSchema = rstDadosSchema.Fields("NomeLayOut").Value
                        

            
            cQuery = IIf(IsNull(rstDadosSchema.Fields("QueryPrincipal").Value), "", rstDadosSchema.Fields("QueryPrincipal").Value)
            
            Set rstDadosRegistos = dDao.GerarResultSet(cQuery)
            
            With rstDadosRegistos
                 'nId = 0
                 cNomeChavePrimaria = IIf(IsNull(rstDadosSchema.Fields("ChavePrimaria").Value), "", rstDadosSchema.Fields("ChavePrimaria").Value)
                 frmProgresso.pbProgresso.Value = 1
                 If .RecordCount > 0 Then
                    nTemRegistros = nTemRegistros + .RecordCount
                    frmProgresso.pbProgresso.Max = rstDadosRegistos.RecordCount
                    .MoveFirst
                    While Not .EOF
                              
                              cNomeArquivo = rstDadosSchema.Fields("nomelayout").Value & "-" & Format(Date, "yyyymmdd") & "-" & Format(Time, "hhmm") & "-" & rstDadosRegistos.Fields(cNomeChavePrimaria).Value & ".xml"
                              
                              Set clDados = GravarArquivoXML_MontarQuerys(rstDadosSchema.Fields("idlayout").Value, cNomeChavePrimaria, rstDadosRegistos.Fields(cNomeChavePrimaria).Value)
                              
                              frmProgresso.lblStatus = "Processando schema : " & cNomeSchema & vbCrLf & _
                              "Gerando Arquivo : " & cNomeArquivo
                             
                              cConteudoArquivoXML = ProcessarArquivoXML_Completo(rstDadosSchema.Fields("nomelayout").Value, clDados)
                              
                              If Not GravarArquivoXML(cLocal & "\" & cNomeArquivo, cConteudoArquivoXML) Then Exit Function
                              
                              frmProgresso.pbProgresso.Value = .AbsolutePosition
                              
                               DoEvents
                              
                              .MoveNext
                    Wend
                 End If
            End With
            rstDadosSchema.MoveNext
   Wend
End If

If nTemRegistros > 0 Then
    dDao.ExecutaSQL "insert into NFE_schemas_xml_EnvioRealizados(UltimoEnvio) values (getdate())"
End If
GerarArquivos_Acao = True



Exit Function
skdjsk:
MsgBox Err.Description

End Function
Public Function ProcessarArquivoXML_Completo(cNomeSchema As String, clDados As Collection) As String
On Error GoTo sadkjsakdj
Dim cRetorno As String

cRetorno = ProcessarArquivoXML_TagXML(cNomeSchema) & ProcessarArquivoXML(cNomeSchema, clDados, ListarSchema(cNomeSchema))

ProcessarArquivoXML_Completo = cRetorno

Exit Function
sadkjsakdj:
MsgBox Err.Description
End Function

Public Function GravarArquivoXML_MontarQuerys(idLayOut As Integer, cChavePrimaria As String, nValorChavePrimaria As Double) As Collection
On Error GoTo skdjskjk
Dim rstQuery As New ADODB.Recordset
Dim clRetorno As New Collection
Set rstQuery = dDao.GerarResultSet("select query,tag from NFE_schemas_xml_Query where idlayout=" & idLayOut & " and tagpai is null")
Dim cQuery As String
Dim cTag As String

With rstQuery
     If .AbsolutePosition > 0 Then
        .MoveFirst
        While Not .EOF
                  cQuery = IIf(IsNull(.Fields("query").Value), "", .Fields("query").Value)
                  If Len(Trim(cQuery)) > 0 Then
                     
                     cTag = IIf(IsNull(.Fields("tag").Value), "", .Fields("tag").Value)
                     
                     cQuery = Replace(UCase(cQuery), ":" & UCase(cChavePrimaria), nValorChavePrimaria)
                     
                     Set rstQuery = dDao.GerarResultSet(cQuery)
                      
                     clRetorno.Add rstQuery, cTag
                     
                  End If
                  .MoveNext
        Wend
     End If
End With

Set GravarArquivoXML_MontarQuerys = clRetorno

Exit Function
skdjskjk:
MsgBox Err.Description

End Function

Public Function GravarArquivoXML(cNomeArquivo As String, cConteudo As String) As Boolean
On Error GoTo skdjskjk

If Dir(cNomeArquivo) <> "" Then
   Kill cNomeArquivo
End If

GravarArquivoXML = GravaArquivoComConteudo(cNomeArquivo, cConteudo)


Exit Function
skdjskjk:
MsgBox Err.Description

End Function
Public Function ProcessarArquivoXML_TagXML(cNomeSchema As String) As String
On Error GoTo skdjsk
Dim cRetorno As String
Dim rstDadosSchema As New ADODB.Recordset

Set rstDadosSchema = ListarDadosSchema(cNomeSchema)
With rstDadosSchema
     If .AbsolutePosition > 0 Then
         .MoveFirst
         cRetorno = "<?xml version=" & """" & .Fields("versaoxml").Value & """" & " encoding=" & """" & .Fields("encoding").Value & """" & "?>"
     End If
End With

ProcessarArquivoXML_TagXML = cRetorno

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Public Function LocalizarTag(Tag As String) As Boolean
On Error GoTo kdksjdkjk

clColecaoTags.Item (Tag)

LocalizarTag = True

Exit Function
kdksjdkjk:
MsgBox Err.Description
End Function

Public Function RegistrarTag(Tag As String, conteudo As String) As Boolean
On Error GoTo kdksjdkjk

clColecaoTags.Add conteudo, Tag


RegistrarTag = True

Exit Function
kdksjdkjk:
MsgBox Err.Description
End Function
Public Function ExtrairTagXML(Tag As String, conteudo As String) As String
On Error GoTo dkfjdkj

Dim cRet As String
Dim nComeco As Integer
Dim Termino As Integer

nComeco = InStr(conteudo, "<" & Tag)

Termino = InStr(conteudo, "</" & Tag & ">") + Len(Tag) + 4

cRet = Mid(conteudo, nComeco, Termino - nComeco)

ExtrairTagXML = cRet

Exit Function
dkfjdkj:
MsgBox Err.Description
End Function

Public Function ProcessarArquivoXML(cNomeSchema As String, clDados As Collection, Optional rstSchema As ADODB.Recordset, Optional bIterar As Boolean) As String
On Error GoTo skdjsk
Dim cArquivoXML As String
Dim rstSubItens As New ADODB.Recordset
Dim cCampo As String
Dim cPadrao As String
Dim cConteudo As String
Dim cTipoCampo As String
'Set rstSchema = ListarSchema(cNomeSchema)
With rstSchema
    If .AbsolutePosition > 0 Then
        If Not bIterar Then
            .MoveFirst
        End If
        Dim cParametros As String
        Dim nRetornoDependenciaTag As Integer
        Dim cMascara As String
        frmProgresso.pbProgresso.Min = 0
        frmProgresso.pbProgresso.Max = rstSchema.RecordCount
        Dim nOcorrenciaMinima As Integer
        While Not .EOF
                Debug.Print Time & " " & .Fields("nometag").Value
                If rstSchema.AbsolutePosition <= frmProgresso.pbProgresso.Max Then
                     frmProgresso.pbProgresso.Value = rstSchema.AbsolutePosition
                     frmProgresso.lblStatus = "Processando Tag : " & .Fields("nometag").Value & vbCrLf & .Fields("DESCRICAOTAG").Value
                End If
                DoEvents
                
                cConteudo = ""

                nRetornoDependenciaTag = ProcessarArquivoXML_Verificar_Dependencia_Tag(cNomeSchema, .Fields("nometag").Value, clDados)
                
                If nRetornoDependenciaTag = 0 Then Exit Function
                
                cParametros = ProcessarArquivoXML_ParametrosTag(cNomeSchema, .Fields("idtag").Value, clDados, IIf(IsNull(.Fields("idtagpai").Value), "", .Fields("idtagpai").Value))
                
                cArquivoXML = cArquivoXML & "<" & .Fields("nometag").Value & cParametros & ">"
                                
                Set rstSubItens = ListarSchema(cNomeSchema, .Fields("idTag").Value)
               
                If rstSubItens.RecordCount > 0 Then
                   cArquivoXML = cArquivoXML & ProcessarArquivoXML(cNomeSchema, clDados, rstSubItens)
                   
                   
                    
                End If
                
                cCampo = IIf(IsNull(.Fields("NomeCampoSistema").Value), "", .Fields("NomeCampoSistema").Value)
                nOcorrenciaMinima = IIf(IsNull(.Fields("ocorrenciaminimo").Value), 0, .Fields("ocorrenciaminimo").Value)
                cMascara = IIf(IsNull(.Fields("mascara").Value), "", .Fields("mascara").Value)
                
                If Len(Trim(cCampo)) > 0 Then
                   cConteudo = ProcessarArquivoXML_PegarConteudoTag(cNomeSchema, clDados, .Fields("idTag").Value, cCampo, IIf(IsNull(.Fields("idTagPai").Value), "", .Fields("idTagPai").Value), IIf(IsNull(.Fields("DeixarSomenteNumero").Value), False, .Fields("DeixarSomenteNumero").Value), IIf(IsNull(.Fields("mascara").Value), "", .Fields("mascara").Value))
                  
                End If
                 
               
                
                If Len(Trim(cConteudo)) = 0 Then
                       cConteudo = IIf(IsNull(.Fields("ValorPadrao").Value), "", .Fields("ValorPadrao").Value)
                Else
                    If nOcorrenciaMinima = -1 Then
                        Dim nValorPadraoIgnorado As String
                        nValorPadraoIgnorado = IIf(IsNull(.Fields("ValorPadrao").Value), "", .Fields("ValorPadrao").Value)
                        If cConteudo = IIf(Len(Trim(cMascara)) > 0, Format(nValorPadraoIgnorado, cMascara), nValorPadraoIgnorado) Then
                           cConteudo = ""
                        End If
                    End If
                End If
              
                If Len(Trim(cConteudo)) > 0 Or rstSubItens.RecordCount > 0 Then
                   cTipoCampo = IIf(IsNull(.Fields("tipocampo").Value), "", .Fields("tipocampo").Value)
                   If cTipoCampo = "" Or (cTipoCampo = "N" And cConteudo <> "0.00") Then
                      cArquivoXML = cArquivoXML & cConteudo & "</" & .Fields("nometag").Value & ">"
                      If cArquivoXML Like "*<" & .Fields("nometag").Value & ">" & "</" & .Fields("nometag").Value & ">*" Then
                         cArquivoXML = Replace(cArquivoXML, "<" & .Fields("nometag").Value & ">" & "</" & .Fields("nometag").Value & ">", "")
                      End If
                   Else
                       cArquivoXML = Replace(cArquivoXML, "<" & .Fields("nometag").Value & ">", "")
                   End If
                Else
                    If rstSubItens.RecordCount = 0 Then
                       If Len(Trim(cParametros)) = 0 Then
                          
                          If IIf(IsNull(.Fields("ocorrenciaminimo").Value), 0, .Fields("ocorrenciaminimo").Value) = 0 Then
                           
                             'If cTipoCampo = "" Then
                                cArquivoXML = Replace(cArquivoXML, "<" & .Fields("nometag").Value & ">", "")
                                'cArquivoXML = Replace(cArquivoXML, "</" & .Fields("nometag").Value & ">", "")
                             'Else
                             '   If cTipoCampo = "N" And cConteudo = "0.00" Then
                             '       cArquivoXML = Replace(cArquivoXML, "<" & .Fields("nometag").Value & ">", "")
                             '   End If
                             'End If
                        
                          Else
                             If nOcorrenciaMinima <> -1 Or cConteudo <> "" Then
                               cArquivoXML = Replace(cArquivoXML, "<" & .Fields("nometag").Value & ">", "<" & .Fields("nometag").Value & "/>")
                             Else
                               cArquivoXML = Replace(cArquivoXML, "<" & .Fields("nometag").Value & ">", "")
                             End If
                          End If
                       Else
                          cArquivoXML = Mid(cArquivoXML, 1, InStrRev(cArquivoXML, ">") - 1) & "/>"
                       End If
                    End If
                End If
                
                If IIf(IsNull(.Fields("iterar").Value), False, .Fields("iterar").Value) Then
                   Dim cNomeTagComDados As String
                   cNomeTagComDados = ProcessarArquivoXML_BuscaNomeTagComOsDados(cNomeSchema, clDados, .Fields("idtag").Value)
                   If ProcessarArquivoXML_AvancarCursor(clDados, cNomeTagComDados) Then
                      If Not ProcessarArquivoXML_PosicaoCursor_EOF(clDados, cNomeTagComDados) Then
                         cArquivoXML = cArquivoXML & ProcessarArquivoXML(cNomeSchema, clDados, rstSchema, True)
                         ProcessarArquivoXML = cArquivoXML
                         Exit Function
                      End If
                   End If
                End If
                .MoveNext
        Wend
    End If
End With

ProcessarArquivoXML = cArquivoXML

Exit Function
skdjsk:
MsgBox Err.Description
Resume Next

End Function
Public Function gerarTagDet() As String
On Error GoTo skjdskj

Dim cConteudo As String
cConteudo = "<cProd>1</cProd><cEAN>7890000544757</cEAN><xProd>PRODUTO DE TESTE</xProd><NCM>95063200</NCM><CFOP>5102</CFOP><uCom>UN</uCom><qCom>1</qCom><vUnCom>10</vUnCom><vProd>10,00</vProd><cEANTrib>7890000544757</cEANTrib><uTrib>UN</uTrib><qTrib>1</qTrib><vUnTrib>10,00</vUnTrib><indTot>1</indTot>"

Exit Function
skjdskj:
MsgBox Err.Description
End Function

Public Function ProcessarArquivoXML_Verificar_Dependencia_Tag(cNomeLayOut As String, cTag As String, clDados As Collection) As Integer
On Error GoTo jfkdsjf
Dim rstQueryDependente As New ADODB.Recordset
Dim rstQuerySQL As New ADODB.Recordset
Dim cValorCampoQuery As String
Dim cNomeCampoQueryDependente As String
Dim cNomeTagPaiQueryDepedente As String
Set rstQueryDependente = dDao.GerarResultSet("select q.* from  NFE_schemas_xml_Query q inner join  NFE_schemas_xml s on s.IdLayOut=q.idLayOut where s.NomeLayOut='" & cNomeLayOut & "' and q.tag='" & cTag & "' and not q.tagpai is null")
If rstQueryDependente.RecordCount > 0 Then
   Dim rstTmpQueryPai As New ADODB.Recordset
   Dim cQuery As String
   cQuery = IIf(IsNull(rstQueryDependente.Fields("query").Value), "", rstQueryDependente.Fields("query").Value)
   
   cNomeCampoQueryDependente = IIf(IsNull(rstQueryDependente.Fields("campotag").Value), "", rstQueryDependente.Fields("campotag").Value)
   cNomeTagPaiQueryDepedente = IIf(IsNull(rstQueryDependente.Fields("tagpai").Value), "", rstQueryDependente.Fields("tagpai").Value)
   
   Set rstTmpQueryPai = clDados(cNomeTagPaiQueryDepedente)
   cValorCampoQuery = rstTmpQueryPai.Fields(cNomeCampoQueryDependente).Value
   cQuery = Replace(cQuery, ":" & cNomeCampoQueryDependente, cValorCampoQuery)
   cNomeTag = IIf(IsNull(rstQueryDependente.Fields("tag").Value), "", rstQueryDependente.Fields("tag").Value)
   If ColecaoItemExiste(clDados, cTag) Then
      clDados.Remove (cTag)
   End If
   Set rstQuerySQL = dDao.GerarResultSet(cQuery)
   
   If rstQuerySQL.RecordCount = 0 Then
      ProcessarArquivoXML_Verificar_Dependencia_Tag = 1
   Else
      ProcessarArquivoXML_Verificar_Dependencia_Tag = 2
   End If
   
    clDados.Add rstQuerySQL, cTag
Else
    ProcessarArquivoXML_Verificar_Dependencia_Tag = 3
End If

Exit Function
jfkdsjf:
ProcessarArquivoXML_Verificar_Dependencia_Tag = 0
 MsgBox Err.Description
Resume Next
End Function
Public Function ProcessarArquivoXML_PegarConteudoTag(cNomeSchema As String, clDados As Collection, cTagID As String, cCampo As String, cTagPaiID As String, bDeixarSomenteNumeros As Boolean, cMascara As String) As String
On Error GoTo skdjsk
Dim cRetorno As String
Dim rstTmp As New ADODB.Recordset

Dim cNomeTagComOsDados As String
Dim cIdtagPai As String

cNomeTagComOsDados = ProcessarArquivoXML_BuscaNomeTagComOsDados(cNomeSchema, clDados, cTagPaiID)

If Len(Trim(cNomeTagComOsDados)) > 0 Then
    Set rstTmp = clDados(cNomeTagComOsDados)
    If rstTmp.AbsolutePosition > 0 Then
        cRetorno = CStr(IIf(IsNull(rstTmp.Fields(cCampo).Value), "", rstTmp.Fields(cCampo).Value))
        If bDeixarSomenteNumeros Then
           cRetorno = DeixarSomenteNumero(cRetorno)
        Else
           cRetorno = DeixarSomenteAlfaNumerico(cRetorno)
        End If
        If Len(Trim(cMascara)) > 0 Then
           cRetorno = Format(cRetorno, cMascara)
        End If
    End If
    ProcessarArquivoXML_PegarConteudoTag = LTrim(RTrim(cRetorno))
    
End If

Exit Function
skdjsk:
MsgBox Err.Description
Resume Next
End Function

Public Function ListarSchema_Cache(cNomeSchema As String, Optional cIdtagPai As String, Optional cIdtag As String) As ADODB.Recordset
On Error GoTo skdjskd

'Dim rstTmp As New ADODB.Recordset
Dim cSQL As String

If rstSchemaCache Is Nothing Then
    cSQL = "select estrutura.*  from NFE_schemas_xml_estrutura estrutura INNER JOIN " & _
                      " NFE_schemas_xml schemas ON estrutura.IdLayout = schemas.IdLayOut where schemas.nomeLayout='" & cNomeSchema & "'" & _
                       " order by cast(estrutura.id as float)"
                      
                      
                      
    Set rstSchemaCache = dDao.GerarResultSet(cSQL)
End If
Dim strBusca As String

If cIdtag = "" And cIdtagPai = "" Then
    strBusca = "and idTagPai is null"
Else
    strBusca = IIf(Len(Trim(cIdtagPai)) > 0, "  IdTagPai='" & cIdtagPai & "'", "")

    strBusca = strBusca & IIf(Len(Trim(cIdtag)) > 0, IIf(Len(strBusca) > 0, " and ", "") & " IdTag='" & cIdtag & "'", "")
End If


rstSchemaCache.MoveFirst
rstSchemaCache.Find strBusca

Set ListarSchema_Cache = rstSchemaCache

Exit Function
skdjskd:
MsgBox Err.Description

End Function

Public Function ProcessarArquivoXML_BuscaNomeTagComOsDados(cNomeSchema As String, clDados As Collection, cTagPaiID As String) As String
On Error GoTo skdjsk

Dim cNomeTagPai As String
Dim cNomeTagComOsDados As String
Dim rstpTmpTagRaiz As New ADODB.Recordset
Set rstpTmpTagRaiz = ListarSchema(cNomeSchema, , cTagPaiID)
With rstpTmpTagRaiz
     If .AbsolutePosition > 0 Then
        
        cNomeTagPai = IIf(IsNull(.Fields("NomeTag").Value), "", .Fields("NomeTag").Value)
        
        If Len(Trim(cNomeTagPai)) > 0 Then
            If ColecaoItemExiste(clDados, cNomeTagPai) Then
               cNomeTagComOsDados = cNomeTagPai
            Else
               If IIf(IsNull(.Fields("idtagpai").Value), "", .Fields("idtagpai").Value) <> "" Then
                   cNomeTagComOsDados = ProcessarArquivoXML_BuscaNomeTagComOsDados(cNomeSchema, clDados, .Fields("idtagpai").Value)
               End If
            End If
        End If
    
     End If
End With

ProcessarArquivoXML_BuscaNomeTagComOsDados = cNomeTagComOsDados

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Public Function ProcessarArquivoXML_AvancarCursor(clDados As Collection, cTagRaiz As String) As Boolean
On Error GoTo skdjsk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = clDados(cTagRaiz)

If rstTmp.RecordCount > 0 Then
   rstTmp.MoveNext
End If

clDados.Remove (cTagRaiz)

clDados.Add rstTmp, cTagRaiz

ProcessarArquivoXML_AvancarCursor = True

Exit Function
skdjsk:
MsgBox Err.Description

 

End Function

Public Function ProcessarArquivoXML_PosicaoCursor_EOF(clDados As Collection, cTagRaiz As String) As Boolean
On Error GoTo skdjsk
Dim cRetorno As String
Dim rstTmp As New ADODB.Recordset
Set rstTmp = clDados(cTagRaiz)

ProcessarArquivoXML_PosicaoCursor_EOF = rstTmp.EOF

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Public Function ProcessarArquivoXML_ParametrosTag(cSchema As String, cIdtag As String, clDados As Collection, cIdtagPai As String) As String
On Error GoTo ksdjskj
Dim cRetorno As String
Dim cValorParametro As String
Dim rstParametros As New ADODB.Recordset

Set rstParametros = ListarSchema_Parametros(cSchema, cIdtag)
With rstParametros
     If .RecordCount > 0 Then
        While Not .EOF
                
                  If IsNull(.Fields("NomeCampoSistema").Value) Then
                     cValorParametro = .Fields("ValorPadrao").Value
                  Else
                     cValorParametro = ProcessarArquivoXML_PegarConteudoTag(cSchema, clDados, cIdtag, .Fields("NomeCampoSistema").Value, cIdtag, False, "")
                  End If
                  cRetorno = cRetorno & " " & .Fields("NomeParametro").Value & "=""" & cValorParametro & """" & " "
                  .MoveNext
        Wend
     End If
End With

ProcessarArquivoXML_ParametrosTag = cRetorno

Exit Function

ksdjskj:
MsgBox Err.Description
End Function
