Attribute VB_Name = "NFE"
 
Private dDaoNFE As New DAO_DinnamuS.conexao
Public nfeDinnamus As New NFeGerarXML.GerarXML
Function GerarArquivosNFE(cLocal As String, nLoja As Integer) As Boolean
        GerarArquivosNFE = nfeDinnamus.GerarArquivosXML(cLocal, nLoja)
End Function
 Function NFe_PegarPDF(cNomeArquivo As String, cProtocolo As String, Caminho As String) As String
On Error GoTo sdjsjkdjsk

NFE_AtualizarProtocolo2 cProtocolo

NFE_AtualizarPathPDF Caminho
Dim ID As Double
ID = Shell(CurDir & "\idanfe.exe " & cNomeArquivo & " PDF")

WaitForAppTerminate CDbl(ID)

Exit Function
sdjsjkdjsk:
MsgBox Err.Description
End Function

Function CarregarMunicipios(cUF As String) As ADODB.Recordset
On Error GoTo kdfjdkjk

Set CarregarMunicipios = dDaoNFE.GerarResultSet("select distinct LTRIM(RTRIM(cep_municipio.municipio)) municipio,cep_municipio.codigo " & _
    "From CEP " & _
        "inner join cep_municipio " & _
            "on cep_municipio.codigo=cep.codmunicipio " & _
    "where cep.uf='" & cUF & "' " & _
    "order by cep_municipio.municipio")

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarregarMunicipios"

End Function


Function CarregarMunicipio(cUF As String, codmunicipio As String) As ADODB.Recordset
On Error GoTo kdfjdkjk

Set CarregarMunicipio = dDaoNFE.GerarResultSet("select distinct LTRIM(RTRIM(cep_municipio.municipio)) municipio,cep_municipio.codigo " & _
    "From CEP " & _
        "inner join cep_municipio " & _
            "on cep_municipio.codigo=cep.codmunicipio " & _
    "where cep.uf='" & cUF & "' and cep.codmunicipio='" & codmunicipio & "' " & _
    "order by cep_municipio.municipio")

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarregarMunicipios"

End Function


Public Function NFE_SiglaUF(nCodigoUF As Integer) As String
On Error GoTo kdfjdkjk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoNFE.GerarResultSet("select nome from cep_uf where codigo=" & nCodigoUF)
If rstTmp.RecordCount = 1 Then
    NFE_SiglaUF = dDaoNFE.GerarResultSet("select nome from cep_uf where codigo=" & nCodigoUF).Fields("nome").Value
Else
    NFE_SiglaUF = "PA"
End If

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - NFE_SiglaUF"

End Function

Function DadosNotaSistema(nCodigoVenda As Double) As ADODB.Recordset
On Error GoTo kdfjdkjk

Set DadosNotaSistema = dDaoNFE.GerarResultSet("select * from dadosorc where codigo=" & nCodigoVenda)

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function

Function DadosNotaNFE(nCodigoVenda As Double) As ADODB.Recordset
On Error GoTo kdfjdkjk

Set DadosNotaNFE = dDaoNFE.GerarResultSet("select * from Nfe_ide where NumeroNotaSistema=" & nCodigoVenda)

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function
Function DadosNotaNFE_PorNumeroNotaFiscal(nCodigoNotaFiscal As Double) As ADODB.Recordset
On Error GoTo kdfjdkjk

Set DadosNotaNFE_PorNumeroNotaFiscal = dDaoNFE.GerarResultSet("select * from Nfe_ide where NumeroNotaFiscal=" & nCodigoNotaFiscal)

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function



Public Function AbrirCnx_NFE() As Boolean
On Error GoTo kdfjdkjk


dDaoNFE.AbrirConexaoUniversal True


AbrirCnx_NFE = True

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function
Public Function getDaoNFE() As DAO_DinnamuS.conexao
       Set getDaoNFE = dDaoNFE
End Function


Function CarregarUF(Optional cUF As String) As ADODB.Recordset
On Error GoTo kdfjdkjk

Set CarregarUF = dDaoNFE.GerarResultSet("select * from cep_uf " & IIf(Len(Trim(cUF)) > 0, "where nome='" & cUF & "'", "") & " ORDER BY NOME")

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function


Function DadosPadrao_NFE(nCodigoLoja As Integer, nCodigoNFEIDE As Double) As Collection
On Error GoTo kdfjdkjk

Dim nCodigoUltimaNotaFiscal As Double
Dim cCNPJ As String

getDaoNFE.IniciarTransaction
getDaoNFE.GetObjetoConexao.IsolationLevel = adXactSerializable

cCNPJ = getDaoNFE.GerarResultSet("select isnull(cnpj,'') cnpj from lojas where codigo=" & nCodigoLoja).Fields("cnpj").Value

If cCNPJ = "" Then
    
    MsgBox "O CNPJ do emitente não foi preenchido no cadastro de loja. Verique as configurações da NFe", vbExclamation
    Exit Function
End If

Dim clRetorno As New Collection
Dim nPrimeiraNota As Double

'InputBox "", "", "select 1 from nfe_ide ide inner join nfe_emit emit on emit.codigonfe=ide.codigonfe where dbo.DeixarSomenteNumeros(emit.cnpj)='" & DeixarSomenteNumero(cCNPJ) & "' and ide.codigonfe<>" & nCodigoNFEIDE

If dDaoNFE.GerarResultSet("select 1 from nfe_ide ide inner join nfe_emit emit on emit.codigonfe=ide.codigonfe where emit.cnpj='" & DeixarSomenteNumero(cCNPJ) & "' and ide.codigonfe<>" & nCodigoNFEIDE).RecordCount = 0 Then
    Dim cret As String
    cret = InputBox("Esta é a primeira nota digite o numero inicial da contagem", "NFE DinnamuS", "1")
    If IsNumeric(cret) Then
        nPrimeiraNota = CDbl(cret)
    End If
End If

If nPrimeiraNota = 0 Then
    Dim nNotaEspacosVazios As Double
    'nNotaEspacosVazios = NFE_ProcurarEspacosNaSequencia(nCodigoLoja)
    If nNotaEspacosVazios = 0 Then
        
        'If dDaoNFE.GerarResultSet("select * from sequencialtabelas where nometabela='NumeroNotaFiscal'").RecordCount = 0 Then
            nCodigoUltimaNotaFiscal = dDaoNFE.GerarResultSet("select isnull(MAX(ide.NumeroNotaFiscal),0) UltimaNota from nfe_ide ide (XLOCK) inner join nfe_emit emit on emit.codigonfe=ide.codigonfe where dbo.DeixarSomenteNumeros(emit.cnpj)='" & DeixarSomenteNumero(cCNPJ) & "'").Fields("UltimaNota").Value
        
            nCodigoUltimaNotaFiscal = nCodigoUltimaNotaFiscal + 1
            
            dDaoNFE.ExecutaSQL "update nfe_ide set numeronotafiscal = " & nCodigoUltimaNotaFiscal & "where codigonfe=" & nCodigoNFEIDE
           ' rstNfe_IDE.Fields("numeronotafiscal").Value = nCodigoUltimaNotaFiscal
        'Else
        '    nCodigoUltimaNotaFiscal = dDaoNFE.GerarNovoCodigoTabela(dDaoNFE.GetObjetoConexao, "NumeroNotaFiscal", True)
        'End If
        
    Else
        nCodigoUltimaNotaFiscal = nNotaEspacosVazios
    End If
Else
    nCodigoUltimaNotaFiscal = nPrimeiraNota
    If Not dDaoNFE.ExecutaSQL("update lojas set nfe_numeronota=" & nCodigoUltimaNotaFiscal & " where codigo=" & nCodigoLoja) Then Exit Function
End If

dDaoNFE.GravarTransacao

clRetorno.Add nCodigoUltimaNotaFiscal, "NumeroNotaFiscal"

Set DadosPadrao_NFE = clRetorno

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - DadosPadrao_NFE"

End Function
Public Function NFE_ProcurarEspacosNaSequencia(nCodigoLoja As Integer) As Double
On Error GoTo kdfjdkjk
Dim nPrimeiraNota As Double
Dim cCNPJ As String
cCNPJ = dDaoNFE.GerarResultSet("select isnull(cnpj,'') cnpj from lojas where codigo=" & nCodigoLoja).Fields("cnpj").Value

nPrimeiraNota = dDaoNFE.GerarResultSet("select  top 1  ide.numeronotafiscal from nfe_ide ide inner join nfe_emit emit on emit.codigonfe=ide.codigonfe where emit.cnpj='" & cCNPJ & "' and not chavedeacesso is null  order  by ide.numeronotafiscal").Fields("numeronotafiscal").Value

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoNFE.GerarResultSet("select ide.numeronotafiscal from nfe_ide ide inner join nfe_emit emit on emit.codigonfe=ide.codigonfe where emit.cnpj='" & cCNPJ & "' and ide.numeronotafiscal >=" & nPrimeiraNota & " and not chavedeacesso is null  order  by ide.numeronotafiscal")

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        Dim nNotaAtual As Double
        While Not .EOF
            nNotaAtual = .Fields("numeronotafiscal").Value
            If .AbsolutePosition = 1 Then
               If nNotaAtual <> nPrimeiraNota Then
                  NFE_ProcurarEspacosNaSequencia = nPrimeiraNota
                  Exit Function
               End If
            End If
            .MoveNext
            If Not .EOF Then
                If nNotaAtual + 1 <> .Fields("numeronotafiscal").Value Then
                   NFE_ProcurarEspacosNaSequencia = nNotaAtual + 1
                   Exit Function
                End If
            End If
        Wend
     End If
End With


Exit Function
kdfjdkjk:
MsgBox Err.Description & " - " & NFE_ProcurarEspacosNaSequencia

End Function
Public Function NFe_GravarDados_Acao(rstNfe_IDE As ADODB.Recordset, rstNfe_EMIT As ADODB.Recordset, rstNfe_DEST As ADODB.Recordset, rstNfe_Prod As ADODB.Recordset, rstNfe_Trans As ADODB.Recordset) As Boolean
On Error GoTo kdfjdkjk

If NFe_GravarDados(rstNfe_IDE, rstNfe_EMIT, rstNfe_DEST, rstNfe_Prod, rstNfe_Trans) Then
   NFe_GravarDados_Acao = getDaoNFE.GravarTransacao
Else
   getDaoNFE.DefazerTransacao
End If


Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function

Private Function NFe_GravarDados(rstNfe_IDE As ADODB.Recordset, rstNfe_EMIT As ADODB.Recordset, rstNfe_DEST As ADODB.Recordset, rstNfe_Prod As ADODB.Recordset, rstNfe_Trans As ADODB.Recordset) As Boolean
On Error GoTo kdfjdkjk
 
rstNfe_IDE.UpdateBatch adAffectCurrent

rstNfe_EMIT.UpdateBatch adAffectCurrent

rstNfe_DEST.UpdateBatch adAffectCurrent

rstNfe_Prod.UpdateBatch adAffectCurrent

rstNfe_Trans.UpdateBatch adAffectAllChapters

NFe_GravarDados = True

Exit Function
kdfjdkjk:
MsgBox Err.Description
 

End Function

Public Function SetarDataSourceCampos(frm_me As Form, rstTmp As ADODB.Recordset, Optional cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    
    If Len(Trim(cContainer)) = 0 Or controle.Container.name = cContainer Then
    If TypeOf controle Is TextBox Then
        If controle.name Like "txt*" Then
           'Debug.Print controle.Name
           Set controle.DataSource = rstTmp
        End If
    ElseIf TypeOf controle Is DTPicker Then
           If controle.name Like "dt*" Then
            'Debug.Print controle.Name
             
             'Set controle.DataSource = rstTmp
           End If
    ElseIf TypeOf controle Is MaskEdBox Then
            If controle.name Like "msk*" Or controle.name Like "dt*" Then
                Set controle.DataSource = rstTmp
            End If
    ElseIf TypeOf controle Is ComboBox Or TypeOf controle Is DataCombo Then
        Debug.Print controle.name
           If controle.name Like "cb*" Then
              Set controle.DataSource = rstTmp
           End If
    ElseIf TypeOf controle Is CheckBox Then
           If controle.name Like "chk*" Then
              Set controle.DataSource = rstTmp
           End If
    ElseIf TypeOf controle Is Image Then
           If controle.name Like "img*" Then
              Set controle.DataSource = rstTmp
           End If
    End If
    End If
Next

SetarDataSourceCampos = True

Exit Function
kjskdjsk:
MsgBox Err.Description & "-SetarDataSourceCampos"

End Function

Function NFe_TipoOperacaoPadrao() As Integer
On Error GoTo kjskdjsk
Dim nCodigo As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("select  codigo from NFE_TipoOperacao where padrao=1")
With rstTmp
     If .AbsolutePosition > 0 Then
        nCodigo = .Fields("codigo").Value
     End If
End With

NFe_TipoOperacaoPadrao = nCodigo

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function

Function NFe_TipoImpDanfePadrao() As Integer
On Error GoTo kjskdjsk
Dim nCodigo As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("select codigo from NFE_TipoImpDanfe where padrao=1")
With rstTmp
     If .AbsolutePosition > 0 Then
        nCodigo = .Fields("codigo").Value
     End If
End With

NFe_TipoImpDanfePadrao = nCodigo

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function

Function NFe_TipoEmissaoPadrao() As Integer
On Error GoTo kjskdjsk
Dim nCodigo As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("select  codigo from NFE_TipoEmissao where padrao=1")
With rstTmp
     If .AbsolutePosition > 0 Then
        nCodigo = .Fields("codigo").Value
     End If
End With

NFe_TipoEmissaoPadrao = nCodigo

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function
Function NFE_VersaoDoLayOut(nCodigoLoja As Integer) As String
On Error GoTo kjskdjsk
Dim cVersao As String
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("SELECT NFE_schemas_xml.VersaoDoLayOut FROM Lojas INNER JOIN NFE_schemas_xml ON Lojas.nfe_versaoLayout = NFE_schemas_xml.IdLayOut where lojas.codigo=" & nCodigoLoja)
With rstTmp
     If .AbsolutePosition > 0 Then
        cVersao = .Fields("VersaoDoLayOut").Value
     End If
End With

NFE_VersaoDoLayOut = cVersao

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function

Function NFE_FinalidadeEmissaoPadrao() As Integer
On Error GoTo kjskdjsk
Dim nCodigo As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("select  codigo from NFE_FinalidadeEmissao where padrao=1")
With rstTmp
     If .AbsolutePosition > 0 Then
        nCodigo = .Fields("codigo").Value
     End If
End With

NFE_FinalidadeEmissaoPadrao = nCodigo

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function
Function NFE_AmbientePadrao(nCodigoLoja As Integer) As Integer
On Error GoTo kjskdjsk
Dim nCodigo As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("select  isnull(nfe_ambiente,1) nfe_ambiente from lojas where codigo=" & nCodigoLoja)
With rstTmp
     If .AbsolutePosition > 0 Then
        nCodigo = .Fields("nfe_ambiente").Value
     End If
End With

NFE_AmbientePadrao = nCodigo

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function



Function NFE_FormaPagamentoPadrao() As Integer
On Error GoTo kjskdjsk
Dim nCodigo As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("select codigo from NFE_FormaPagamento where padrao=1")
With rstTmp
     If .AbsolutePosition > 0 Then
        nCodigo = .Fields("codigo").Value
     End If
End With

NFE_FormaPagamentoPadrao = nCodigo

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function


Public Function AtualizarCampos(frm_me As Form, ByRef rstTmp As ADODB.Recordset, cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    If Len(Trim(cContainer)) = 0 Or controle.Container.name = cContainer Then
        If TypeOf controle Is TextBox Then
            If controle.name Like "txt*" Then
               If Len(Trim(controle.DataField)) > 0 Then
                  rstTmp.Fields(controle.DataField).Value = controle.Text
               End If
            End If
        ElseIf TypeOf controle Is MaskEdBox Then
                'Debug.Print controle.name & " " & controle.DataField & " " & controle
                If controle.name Like "msk*" Or controle.name Like "dt*" Then
                    If Len(Trim(controle.DataField)) > 0 Then
                        rstTmp.Fields(controle.DataField).Value = controle
                    End If
                End If
        ElseIf TypeOf controle Is DataCombo Then
                Debug.Print controle.name & " - " & controle.DataField & " - " & controle.BoundText

               If controle.name Like "cb*" Then
                  If Len(Trim(controle.DataField)) > 0 And Len(controle.BoundText) > 0 Then
                     rstTmp.Fields(controle.DataField).Value = controle.BoundText
                  End If
               End If
        ElseIf TypeOf controle Is ComboBox Then
               If controle.name Like "cb*" Then
                  If Len(Trim(controle.DataField)) > 0 Then
                     rstTmp.Fields(controle.DataField).Value = controle
                  End If
               End If
        ElseIf TypeOf controle Is Image Then
               If controle.name Like "img*" Then
                  'Set controle.DataSource = rstTmp
               End If
        ElseIf TypeOf controle Is CheckBox Then
               If controle.name Like "chk*" Then
                  rstTmp.Fields(controle.DataField).Value = controle.Value
               End If
               
        End If
        
    End If
Next

AtualizarCampos = True

Exit Function
kjskdjsk:
MsgBox Err.Description
Resume Next
End Function
Public Function LimparCampos_UI(frm_me As Form, Optional cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    If Len(Trim(cContainer)) = 0 Or controle.Container.name = cContainer Then
        If TypeOf controle Is TextBox Then
            If controle.name Like "txt*" Then
               controle.Text = ""
            End If
        ElseIf TypeOf controle Is MaskEdBox Then
                If controle.name Like "msk*" Or controle.name Like "dt*" Then
                    controle = ""
                End If
        ElseIf TypeOf controle Is CheckBox Then
                If controle.name Like "chk*" Then
                    controle.Value = 0
                End If
        ElseIf TypeOf controle Is DataCombo Then
               If controle.name Like "cb*" Then
                  controle.BoundText = ""
               End If
        ElseIf TypeOf controle Is ComboBox Then
               If controle.name Like "cb*" Then
                  controle = ""
               End If
        End If
    End If
Next

LimparCampos_UI = True

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function
Function CarregarAliquota(cCodAliquotaICMS As String, cUFDestinatario As String, cUFEmitente As String, nAliquotaICMsProduto As Currency) As Currency
On Error GoTo dfjdkjk
Dim nAliquota As Currency


If cUFDestinatario = cUFEmitente Then
   nAliquota = nAliquotaICMsProduto
Else
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = getDao.GerarResultSet("select icms_do_estado percentual from aliquotas_uf where CodigoAliquota='" & cCodAliquotaICMS & "' and uf ='" & cUFDestinatario & "'")
   With rstTmp
        If .AbsolutePosition > 0 Then
            nAliquota = IIf(IsNull(.Fields("percentual").Value), 0, .Fields("percentual").Value)
        End If
   End With
End If

CarregarAliquota = nAliquota

Exit Function
dfjdkjk:
MsgBox Err.Description & " - CarregarAliquota"
End Function
Function ObterCfopEstadual() As String
On Error GoTo ksjdksj

Dim cfop As String

cfop = BuscarCampoNoRstSemError(Form1.lojaAtual.Recordset, "cfop_subs_trib_estadual")

ObterCfopEstadual = cfop


Exit Function
ksjdksj:
MsgBox Err.Description
End Function
Function ObterCfopInterestadual() As String
On Error GoTo ksjdksj

Dim cfop As String

cfop = BuscarCampoNoRstSemError(Form1.lojaAtual.Recordset, "cfop_subs_trib_interestadual")

ObterCfopInterestadual = cfop


Exit Function
ksjdksj:
MsgBox Err.Description
End Function
Function ObterCfopInternacional() As String
On Error GoTo ksjdksj

On Error GoTo ksjdksj

Dim cfop As String

cfop = BuscarCampoNoRstSemError(Form1.lojaAtual.Recordset, "cfop_subs_trib_internacional")

ObterCfopInternacional = cfop


Exit Function
ksjdksj:
MsgBox Err.Description
End Function


Function CarregarDadosNFe_UI_Prod(rstNfe_IDE As ADODB.Recordset, rstNfe_Prod As ADODB.Recordset, _
nCodigoNFE As Double, cUFDestinatario As String, cUFEmitente As String, nDescontoTotal As Currency, _
nCodigoNotaPrincipal As Double, TipoDocID As String, DataEmissao As Date, IsentoICMS As Boolean, bOutrasOP As Boolean, PaisDestinatario As String) As Boolean

On Error GoTo kksjk

Dim rstDadosOrc As New ADODB.Recordset
Dim rstDadosLoja As ADODB.Recordset
Dim rstItensOrc As ADODB.Recordset
Dim nValorRateadoDesconto As Currency
Dim nValorDescontoItem As Currency
Dim nDescontoItemColocadoOrcamento As Currency
Dim nDescontoAtacadoItemColocadoOrcamento As Currency
Dim nTotalItens As Currency
Dim rstDadosProduto As ADODB.Recordset
Dim bFazCST_De_Para As Boolean

Set rstDadosOrc = getDaoNFE.GerarResultSet("select isnull(nota_cfop,'') nota_cfop , codigovenda from dadosorc  where dadosorc.codigo=" & rstNfe_IDE.Fields("NumeroNotaSistema").Value)


If nCodigoNotaPrincipal = 0 Then
    Set rstItensOrc = getDaoNFE.GerarResultSet("select * from itensorc where not itensorc.codprod is null and itensorc.codigo=" & rstNfe_IDE.Fields("NumeroNotaSistema").Value & " order by seq")
Else
    Set rstItensOrc = getDaoNFE.GerarResultSet("select io.* from dadosorc do inner join itensorc io on io.codigo=do.codigo where not io.codprod is null and do.codigo in (" & _
"select n.nota from dadosunificacao d " & _
"    inner join notasunificadas n " & _
    "   on N.docgerado = d.docgerado " & _
    "where d.notaprincipal=" & nCodigoNotaPrincipal & ") order by io.seq")

End If

Set rstNfe_Prod = getDaoNFE.Gerar_ResultSet_Editaval("SELECT * FROM NFE_Prod WHERE CODIGONFE=" & nCodigoNFE, adOpenStatic, adLockBatchOptimistic)

If rstItensOrc.RecordCount > 0 Then
   rstItensOrc.MoveFirst
   While Not rstItensOrc.EOF
            nTotalItens = nTotalItens + rstItensOrc.Fields("total").Value
            rstItensOrc.MoveNext
   Wend
End If
Dim Devolucao As Boolean
Dim cNomeProduto As String
With rstNfe_Prod
     If .RecordCount = 0 Then
        rstItensOrc.MoveFirst
        Dim nsubTotalItens As Currency
        Dim nValorItem As Currency
        Dim nCasasDecimais As Integer
        Dim nSEq As Double
        Dim AliquotaPadraoEmitente  As Currency
        Dim cST As String
        Dim complementoNomeProduto As String
        While Not rstItensOrc.EOF
            Set rstDadosProduto = NFE_ConsultarProduto(rstItensOrc.Fields("codprod").Value, Form1.lojaAtual.Recordset!Codigo)
            If rstDadosProduto.AbsolutePosition > 0 Then
                .AddNew
                .Fields("codigonfe").Value = nCodigoNFE
                .Fields("CodigoNFEProduto").Value = GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao.ConnectionString, "NFE_PROD")
                nSEq = nSEq + 1
                If nCodigoNotaPrincipal > 0 Or Trim(IIf(IsNull(rstItensOrc.Fields("seq").Value), "", rstItensOrc.Fields("seq").Value)) = "" Then
                    .Fields("item").Value = nSEq
                Else
                    .Fields("item").Value = rstItensOrc.Fields("seq").Value
                End If
                .Fields("CodigoProduto").Value = rstDadosProduto.Fields("codigo").Value
                
                complementoNomeProduto = rstDadosProduto.Fields("cor").Value & " " & rstDadosProduto.Fields("tamanho").Value
                cNomeProduto = Trim(Left(rstDadosProduto.Fields("nome").Value & IIf(Len(Trim(complementoNomeProduto)) > 0, " " & complementoNomeProduto, ""), 120))
                .Fields("NOME").Value = cNomeProduto
                
                .Fields("UNComercial").Value = TratarNulo(rstDadosProduto.Fields("unidade").Value, "UN")
                .Fields("QtdComercial").Value = TratarNulo(rstItensOrc.Fields("quantidade").Value, 1)
                .Fields("CEST").Value = TratarNulo(rstDadosProduto.Fields("CEST").Value, "")
                .Fields("NCM").Value = TratarNulo(rstDadosProduto.Fields("ncm").Value, "")
                .Fields("UNTributaval").Value = TratarNulo(rstDadosProduto.Fields("unidade").Value, "UN")
                .Fields("QtdTributaval").Value = TirarVirgulaColocaPonto_Numero(TratarNulo(rstItensOrc.Fields("quantidade").Value, 1))
                
                nValorDescontoItem = 0
                If nDescontoTotal > 0 Then
                    nValorDescontoItem = Round2(nDescontoTotal * (rstItensOrc.Fields("total").Value / nTotalItens), 2)
                    nValorRateadoDesconto = nValorRateadoDesconto + nValorDescontoItem
                    If rstItensOrc.AbsolutePosition = rstItensOrc.RecordCount Then ' ultimo registro
                       If nValorRateadoDesconto < nDescontoTotal Then ' rateo a menos
                          nValorDescontoItem = nValorDescontoItem + (nDescontoTotal - nValorRateadoDesconto)
                       ElseIf nValorRateadoDesconto > nDescontoTotal Then
                          nValorDescontoItem = nValorDescontoItem - (nValorRateadoDesconto - nDescontoTotal)
                       End If
                    End If
                End If
                
                
                nDescontoItemColocadoOrcamento = CCur(TratarNulo(rstItensOrc.Fields("descv").Value, "0"))
                
                nDescontoAtacadoItemColocadoOrcamento = CCur(TratarNulo(rstItensOrc.Fields("descatacadoitem").Value, "0"))
                
                nValorDescontoItem = nValorDescontoItem + nDescontoItemColocadoOrcamento + nDescontoAtacadoItemColocadoOrcamento
                
                nCasasDecimais = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("arredondamento_desc").Value), 2, Form1.lojaAtual.Recordset.Fields("arredondamento_desc").Value)
                
                If nCasasDecimais > 0 Then
                    
                    Dim cTamanhoDecimais  As String
            
                    cTamanhoDecimais = getDaoNFE().GerarResultSet("select isnull(preco_decimais,0) preco_decimais from cadproduto cp inner join itensgradeproduto ig on cp.chaveunica=ig.codigo where ig.chaveunica=" & rstItensOrc.Fields("codprod").Value).Fields("preco_decimais").Value

                    nsubTotalItens = Round2(rstItensOrc.Fields("preco").Value * rstItensOrc.Fields("quantidade").Value, 2)

                    If rstItensOrc.Fields("preco").Value = Round2(rstItensOrc.Fields("preco").Value, 2) Then
                        .Fields("ValorUnitComercial").Value = Round2(TirarVirgulaColocaPonto_Numero(TratarNulo(Round2(rstItensOrc.Fields("preco").Value, 2), "0")), 2)
                        .Fields("ValorUnitTributario").Value = Round2(TirarVirgulaColocaPonto_Numero(TratarNulo(Round2(rstItensOrc.Fields("preco").Value, 2), "0")), 2)
                    Else
                        .Fields("ValorUnitComercial").Value = TirarVirgulaColocaPonto_Numero(TratarNulo(Round2(rstItensOrc.Fields("preco").Value, cTamanhoDecimais), "0"))
                        .Fields("ValorUnitTributario").Value = TirarVirgulaColocaPonto_Numero(TratarNulo(Round2(rstItensOrc.Fields("preco").Value, cTamanhoDecimais), "0"))
                    End If
                    .Fields("desconto").Value = IIf(nValorDescontoItem = 0, 0, TirarVirgulaColocaPonto_Numero(Round2(nValorDescontoItem, 2)))
                Else
                     nValorItem = Round2(rstItensOrc.Fields("total").Value / rstItensOrc.Fields("quantidade").Value, 2)
                
                    .Fields("ValorUnitComercial").Value = Round2(TirarVirgulaColocaPonto_Numero(TratarNulo(nValorItem, "0")), 2)
                
                    .Fields("ValorUnitTributario").Value = Round2(TirarVirgulaColocaPonto_Numero(TratarNulo(nValorItem, "0")), 2)
                    
                    .Fields("desconto").Value = 0
                    
                    nsubTotalItens = rstItensOrc.Fields("total").Value
                    
                End If
                
                .Fields("Total").Value = TirarVirgulaColocaPonto_Numero(TratarNulo(Round2(nsubTotalItens, 2), 0))
                .Fields("EAN").Value = rstDadosProduto.Fields("codbarraint").Value
                .Fields("seguro").Value = 0
                .Fields("frete").Value = 0
                .Fields("EXTTIPI").Value = ""
                'MsgBox "cProdANP " & rstDadosProduto.Fields("cProdANP").Value
                If Trim(rstDadosProduto.Fields("cProdANP").Value) <> "" Then
                    .Fields("cProdANP").Value = rstDadosProduto.Fields("cProdANP").Value
                    .Fields("UFCons").Value = cUFDestinatario ''rstDadosProduto.Fields("cProdANP").Value
                End If
                Dim cfopVenda As String
                Dim cstprod As String
                
                cstprod = TratarNulo(rstDadosProduto.Fields("Fiscal_STFaturamento").Value, "00")
                               
                If cstprod = "60" Or cstprod = "500" Then
                    Dim cfopSubs As String
                    If LTrim(RTrim(PaisDestinatario)) = "1058" Then
                        If cUFDestinatario = cUFEmitente Then
                           cfopSubs = ObterCfopEstadual
                           cfopVenda = IIf(cfopSubs = "", "5.405", cfopSubs)
                        Else
                           cfopSubs = ObterCfopInterestadual
                         
                           cfopVenda = IIf(cfopSubs = "", "6.404", cfopSubs)
                        End If
                    Else
                        
                        cfopVenda = ObterCfopInternacional
                        
                    End If
                Else
                   
                    If cUFDestinatario = cUFEmitente Then
                        cfopVenda = "5.102"
                    Else
                        cfopVenda = "6.102"
                    End If
                  
                End If
                
                
                
                .Fields("CFOP").Value = IIf(rstDadosOrc.Fields("nota_cfop").Value = "", cfopVenda, rstDadosOrc.Fields("nota_cfop").Value)
                
                .Fields("RegimeTributario").Value = TratarNulo(rstDadosProduto.Fields("regimetributario").Value, "1")
                
                If Left(Trim(.Fields("CFOP").Value), 1) = "7" Then
                   If .Fields("RegimeTributario").Value = "1" Then
                       .Fields("SituacaoTributaria").Value = "41"
                   Else
                       .Fields("SituacaoTributaria").Value = "300"
                   End If
                Else
                
                
                
                    Dim CFOP_NaoIncidente As Boolean
                    
                    If dDaoNFE.GerarResultSet("SELECT top 1 1 FROM NFE_CFOP WHERE nome LIKE 'DEVOLU%' and codigo='" & .Fields("CFOP").Value & "'").RecordCount > 0 Then
                       Devolucao = True
                    End If
                    
                    
                    If dDaoNFE.GerarResultSet("SELECT top 1 1 FROM NFE_CFOP WHERE codigo='" & .Fields("CFOP").Value & "' and naoincidente = 1").RecordCount > 0 Then
                       CFOP_NaoIncidente = True
                    End If

                    
                    If Devolucao Then
                       If .Fields("RegimeTributario").Value = "2" Then
                          .Fields("SituacaoTributaria").Value = "900"
                       Else
                       
                       
                          .Fields("SituacaoTributaria").Value = TratarNulo(rstDadosProduto.Fields("Fiscal_STFaturamento").Value, "00")
                       End If
                    Else
                          .Fields("SituacaoTributaria").Value = TratarNulo(rstDadosProduto.Fields("Fiscal_STFaturamento").Value, "00")
                    End If
                End If
                .Fields("OrigemdoProduto").Value = TratarNulo(rstDadosProduto.Fields("OrigemdoProduto").Value, 0)
                .Fields("TipoImposto").Value = 1
                If Left(.Fields("CFOP").Value, 1) = "5" Then
                    .Fields("AliqoutaICMS").Value = CarregarAliquota(TratarNulo(rstDadosProduto.Fields("codaliquota").Value, "0"), cUFDestinatario, cUFEmitente, TratarNulo(rstDadosProduto.Fields("Percentualdeicms").Value, 0))
                Else
                   If Left(Trim(.Fields("CFOP").Value), 1) <> "7" And CFOP_NaoIncidente = False Then
                       If Devolucao Then
                          .Fields("AliqoutaICMS").Value = CarregarAliquota(TratarNulo(rstDadosProduto.Fields("codaliquota").Value, "0"), cUFDestinatario, cUFEmitente, TratarNulo(rstDadosProduto.Fields("Percentualdeicms").Value, 0))
                       Else
                          If cUFDestinatario <> cUFEmitente Then
                            If .Fields("OrigemdoProduto").Value = 0 Then
                                .Fields("AliqoutaICMS").Value = "12"
                            Else
                               .Fields("AliqoutaICMS").Value = "4"
                            End If
                          Else
                            .Fields("AliqoutaICMS").Value = CarregarAliquota(TratarNulo(rstDadosProduto.Fields("codaliquota").Value, "0"), cUFEmitente, cUFEmitente, TratarNulo(rstDadosProduto.Fields("Percentualdeicms").Value, 0))
                          End If
                       End If
                    Else
                        .Fields("AliqoutaICMS").Value = 0
                    End If
                End If
                
                .Fields("ModalidadeDetBaseCalc").Value = TratarNulo(rstDadosProduto.Fields("modalidade_determina_bc").Value, 0)
                .Fields("PercentualReducaoBC").Value = TratarNulo(rstDadosProduto.Fields("Fiscal_ReducaoBaseCalcICMS").Value, 0)
                .Fields("ModalidadetBaseCalc_ST").Value = TratarNulo(rstDadosProduto.Fields("modalidade_determina_bc_st").Value, 0)
                .Fields("AliquotaICMS_ST").Value = 0
                .Fields("BaseCalcICMS_ST").Value = 0
                .Fields("ValorICMS_ST").Value = 0
                .Fields("perc_margem_valor_adic_st").Value = 0
                .Fields("perc_reducao_bc_st").Value = TratarNulo(rstDadosProduto.Fields("perc_reducao_bc_st").Value, 0)
                .Fields("vBCSTRet").Value = TratarNulo(rstDadosProduto.Fields("vBCSTRet").Value, 0)
                .Fields("vICMSSTRet").Value = TratarNulo(rstDadosProduto.Fields("vICMSSTRet").Value, 0)
                .Fields("icms_sn_101_aliqaplic").Value = TratarNulo(rstDadosProduto.Fields("icms_sn_101_aliqaplic").Value, 0)
                .Fields("icms_sn_101_vlrcred").Value = TratarNulo(rstDadosProduto.Fields("icms_sn_101_vlrcred").Value, 0)
                .Fields("AliquotaIPI").Value = TratarNulo(rstDadosProduto.Fields("percentualipi").Value, 0)
                .Fields("valorIPI").Value = 0
                
                
                .Fields("valorpis").Value = 0
                .Fields("valorcofins").Value = 0
                
                .Fields("pis_cst").Value = TratarNulo(rstDadosProduto.Fields("pis_cst").Value, 0)
                .Fields("cofins_cst").Value = TratarNulo(rstDadosProduto.Fields("cofins_cst").Value, 0)
                
                .Fields("pis_cst").Value = TratarNulo(rstDadosProduto.Fields("pis_cst").Value, 0)
                .Fields("cofins_cst").Value = TratarNulo(rstDadosProduto.Fields("cofins_cst").Value, 0)
                
                .Fields("pis_aliquota").Value = TratarNulo(rstDadosProduto.Fields("pis_aliquota").Value, 0)
                .Fields("cofins_aliquota").Value = TratarNulo(rstDadosProduto.Fields("cofins_aliquota").Value, 0)
                
                
                .Fields("ibs_cbs_cst").Value = TratarNulo(rstDadosProduto.Fields("ibs_cbs_cst").Value, 0)
                .Fields("cClassTrib").Value = TratarNulo(rstDadosProduto.Fields("ibs_cbs_cclasstrib").Value, 0)
                .Fields("pIBSUF").Value = TirarVirgulaColocaPonto_Numero(Str(TratarNulo(Form1.lojaAtual.Recordset!ibs_aliquota_uf, 0)))
                .Fields("pIBSMun").Value = TirarVirgulaColocaPonto_Numero(Str(TratarNulo(Form1.lojaAtual.Recordset.Fields("ibs_aliquota_municipio").Value, 0)))
                .Fields("pCBS").Value = TirarVirgulaColocaPonto_Numero(Str(TratarNulo(Form1.lojaAtual.Recordset.Fields("cbs_aliquota").Value, 0)))
                
                

                If Not bOutrasOP Then
                   .Fields("SituacaoIPI").Value = "52"
                Else
                   .Fields("SituacaoIPI").Value = TratarNulo(rstDadosProduto.Fields("SituacaoTributariaIPI").Value, "52")
                 End If
                .Fields("vTotTrib").Value = Imposto_Calcular_Produto(rstNfe_IDE.Fields("NumeroNotaSistema").Value, rstItensOrc.Fields("idunico").Value)
                .UpdateBatch adAffectCurrent
                If Not NFE_ICMS_Calcular(rstNfe_Prod) Then
                    MsgBox "Verificar dados fiscais do icms do produto [" & rstDadosProduto.Fields("nome").Value & "]", vbExclamation
                    Exit Function
                End If
                              
                
                If Not NFE_PIS_Calcular(rstNfe_Prod, rstItensOrc.Fields("quantidade").Value, CFOP_NaoIncidente) Then
                     MsgBox "Verificar dados fiscais do PIS do produto [" & rstDadosProduto.Fields("nome").Value & "]", vbExclamation
                    Exit Function
                End If
                
                If Not NFE_COFINS_Calcular(rstNfe_Prod, rstItensOrc.Fields("quantidade").Value, CFOP_NaoIncidente) Then
                     MsgBox "Verificar dados fiscais do COFINS do produto [" & rstDadosProduto.Fields("nome").Value & "]", vbExclamation
                    Exit Function
                End If
                
                If Not NFE_IPI_Calcular(rstNfe_Prod, CFOP_NaoIncidente) Then
                     MsgBox "Verificar dados fiscais do ipi do produto [" & rstDadosProduto.Fields("nome").Value & "]", vbExclamation
                    Exit Function
                End If
                
                  If Not NFE_IBS_CBS_Calcular(rstNfe_Prod) Then
                    MsgBox "Verificar dados fiscais do ibs/cbs do produto [" & rstDadosProduto.Fields("nome").Value & "]", vbExclamation
                    Exit Function
                End If
                
                
                If (cUFDestinatario <> cUFEmitente) And (IsentoICMS Or TipoDocID = "CPF") Then
                    cST = .Fields("SituacaoTributaria").Value
                    If cST = "00" Or cST = "20" Or cST = "40" & cST = "41" Or _
                        cST = "60" Or cST = "102" Or cST = "103" Or cST = "400" Or cST = "500" Then
                        AliquotaPadraoEmitente = TratarNulo(rstDadosProduto.Fields("Percentualdeicms").Value, 0)
                        If Not CalcularICMSUFDest(DataEmissao, cUFDestinatario, rstNfe_Prod, AliquotaPadraoEmitente) Then
                            MsgBox "Não foi possível calcular a diferença de aliquotas(DIFAL) [" & rstDadosProduto.Fields("nome").Value & "]", vbExclamation
                        End If
                    End If
                End If
                
                rstItensOrc.MoveNext
            Else
                 Exit Function
            End If
        Wend
        'prepara grid para edicao em caso de devolução
               
        
     End If
End With


CarregarDadosNFe_UI_Prod = True

Exit Function


kksjk:
MsgBox Err.Description & " - produto : " & cNomeProduto & " - CarregarDadosNFe_UI_Prod"
 
End Function

Function CalcularICMSUFDest(DataEmissao As Date, UFDest As String, rstDadosProdutos As ADODB.Recordset, AliquotaPadraoEmitente As Currency) As Boolean
On Error GoTo sldslkd
Dim CodigoNFEProduto As Long
Dim vBCUFDest  As Currency
Dim pICMSUFDest As Currency
Dim pICMSInter As Currency
Dim pICMSInterPart As Currency
Dim vICMSUFDest As Currency
Dim vICMSUFRemet As Currency
Dim vFCPUFDest As Currency
Dim pFCPUFDest As Currency
Dim OrigemProduto As Integer
Dim AliquotaVenda As Currency
Dim SQL As String
Dim rstTmp  As ADODB.Recordset
Dim vDIFAL As Currency
Dim pDIFAL As Currency
Dim Regimetributatio As Integer

OrigemProduto = IIf(IsNull(rstDadosProdutos.Fields("OrigemDoProduto").Value), 0, rstDadosProdutos.Fields("OrigemDoProduto").Value)

Regimetributatio = IIf(IsNull(rstDadosProdutos.Fields("regimetributario").Value), 0, rstDadosProdutos.Fields("regimetributario").Value)

AliquotaVenda = IIf(IsNull(rstDadosProdutos.Fields("AliqoutaICMS").Value), 0, rstDadosProdutos.Fields("AliqoutaICMS").Value)
'1
vBCUFDest = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)

SQL = "select au.icms_do_estado percentual, au.fcp from aliquotas_uf au " & _
        "inner join aliquotas a  " & _
            "on a.codigo=au.codigoaliquota " & _
    "where a.icms=" & AliquotaPadraoEmitente & " and au.uf='" & UFDest & "'"


Set rstTmp = dDaoNFE.GerarResultSet(SQL)
'2
If rstTmp.RecordCount > 0 Then
    pFCPUFDest = IIf(IsNull(rstTmp.Fields("fcp").Value), 0, rstTmp.Fields("fcp").Value)
End If

If pFCPUFDest = 0 Then
   pFCPUFDest = 2
End If

'3
If rstTmp.RecordCount > 0 Then
    pICMSUFDest = IIf(IsNull(rstTmp.Fields("percentual").Value), 0, rstTmp.Fields("percentual").Value)
End If
'4
If OrigemProduto = 0 Then
   pICMSInter = 12
Else
   pICMSInter = 4
End If
'5
If Year(DataEmissao) = 2016 Then
    pICMSInterPart = 40
ElseIf Year(DataEmissao) = 2017 Then
    pICMSInterPart = 60
ElseIf Year(DataEmissao) = 2018 Then
    pICMSInterPart = 80
Else
    pICMSInterPart = 100
End If
'6
vFCPUFDest = Round2(vBCUFDest * (pFCPUFDest / 100), 2)

pDIFAL = pICMSUFDest - pICMSInter
If pDIFAL < 0 Then
   'pDIFAL = 0
End If

vDIFAL = Round2(vBCUFDest * (pDIFAL / 100), 2)

'7

vICMSUFDest = Round2(vDIFAL * ((pICMSInterPart) / 100), 2)

'8
'If Regimetributatio = 1 Then
   vICMSUFRemet = Round2(vDIFAL * ((100 - pICMSInterPart) / 100), 2)
'End If

rstDadosProdutos.Fields("vBCUFDest").Value = vBCUFDest
rstDadosProdutos.Fields("pICMSUFDest").Value = pICMSUFDest
rstDadosProdutos.Fields("pICMSInter").Value = pICMSInter
rstDadosProdutos.Fields("pICMSInterPart").Value = pICMSInterPart
rstDadosProdutos.Fields("vICMSUFDest").Value = vICMSUFDest
rstDadosProdutos.Fields("vICMSUFRemet").Value = vICMSUFRemet
rstDadosProdutos.Fields("vFCPUFDest").Value = vFCPUFDest
rstDadosProdutos.Fields("pFCPUFDest").Value = pFCPUFDest

rstDadosProdutos.UpdateBatch adAffectAllChapters

CalcularICMSUFDest = True

Exit Function
sldslkd:
MsgBox Err.Description
End Function
Function CarregarDadosNFe_UI_Transp(nCodigoNFE As Double, rstNfe_Transp As ADODB.Recordset, rstNfe_Vol As ADODB.Recordset) As Boolean
On Error GoTo kksjk

 
Set rstNfe_Transp = getDaoNFE.Gerar_ResultSet_Editaval("select * from nfe_transp where codigonfe = " & nCodigoNFE, adOpenStatic, adLockBatchOptimistic)
If rstNfe_Transp.RecordCount = 0 Then
    With rstNfe_Transp
         .AddNew
         !CodigoNFE_Transp = GerarNovoCodigoTabela(rstNfe_Transp.ActiveConnection, "nfe_transp")
         !CodigoNFE = nCodigoNFE
         !CodigoTransp = 0
         !ModalidadeFrete = 9
    End With
End If


Set rstNfe_Vol = getDaoNFE.Gerar_ResultSet_Editaval("select * from nfe_vol where codigonfe = " & nCodigoNFE, adOpenStatic, adLockBatchOptimistic)

CarregarDadosNFe_UI_Transp = True
Exit Function
kksjk:
MsgBox Err.Description

End Function

Function NFE_ConsultarProduto(nIG_ChaveUnica As Double, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskdj

Dim cSQL As String

cSQL = "select isnull(ig.cor,'') cor,isnull(ig.tamanho,'') tamanho ,isnull(cp.cest,'') cest, isnull(l.pis_aliquota,0) pis_aliquota, isnull(l.cofins_aliquota,0) cofins_aliquota, isnull(cp.pis_cst,0) pis_cst,isnull(cp.cofins_cst,0) cofins_cst , isnull(cp.cProdANP,'') cProdANP , isnull(cp.unidade,'UN') unidade, cp.nome, " & _
"isnull(cp.Percentualipi,0) Percentualipi,  isnull(cp.SituacaoTributariaIPI,'52') SituacaoTributariaIPI, cp.Codaliquota, cp.codigo,isnull(cp.codigonbn,'') ncm, ig.codbarraint, " & _
"isnull((select regime_destino from cst_de_para where loja=" & nLoja & " and cst_origem=cp.Fiscal_STFaturamento),cp.regimetributario) regimetributario, " & _
"isnull((select cst_destino from cst_de_para where loja=" & nLoja & " and cst_origem=cp.Fiscal_STFaturamento),cp.Fiscal_STFaturamento) Fiscal_STFaturamento, " & _
"isnull(cp.Percentualdeicms,0) Percentualdeicms,isnull(cp.Origemdoproduto,'1') Origemdoproduto, " & _
" isnull(cp.modalidade_determina_bc,1) modalidade_determina_bc,isnull(cp.Fiscal_ReducaoBaseCalcICMS,0) Fiscal_ReducaoBaseCalcICMS, isnull(cp.aliquota_icms_st,0) aliquota_icms_st, isnull(cp.modalidade_determina_bc_st,0) modalidade_determina_bc_st , isnull(cp.perc_reducao_bc_st,0) perc_reducao_bc_st , " & _
" isnull(cp.perc_margem_valor_adic_st,0) perc_margem_valor_adic_st, isnull(cp.vBCSTRet,0) vBCSTRet, isnull(cp.vICMSSTRet,0) vICMSSTRet ,isnull(cp.icms_sn_101_aliqaplic,0) icms_sn_101_aliqaplic, isnull(cp.icms_sn_101_vlrcred ,0) icms_sn_101_vlrcred " & _
" , ibs_cbs_cst, ibs_cbs_cclasstrib " & _
"from cadproduto cp inner join lojas l on l.codigo=cp.loja  inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where ig.chaveunica=" & nIG_ChaveUnica

Set NFE_ConsultarProduto = getDaoNFE.GerarResultSet(cSQL)

Exit Function
skdjskdj:
MsgBox Err.Description & " - NFE_ConsultarProduto"
End Function
Function NFE_ConsultarProduto_PeloSequencial(nIG_ChaveUnica As Double, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskdj

Dim cSQL As String

cSQL = "select isnull(cp.unidade,'UN') unidade, cp.nome, isnull(cp.Percentualipi,0) Percentualipi,  isnull(cp.SituacaoTributariaIPI,'52') SituacaoTributariaIPI, cp.Codaliquota, cp.codigo,isnull(cp.codigonbn,'') ncm, ig.codbarraint, " & _
"isnull((select regime_destino from cst_de_para where loja=" & nLoja & " and cst_origem=cp.Fiscal_STFaturamento),cp.regimetributario) regimetributario, " & _
"isnull((select cst_destino from cst_de_para where loja=" & nLoja & " and cst_origem=cp.Fiscal_STFaturamento),cp.Fiscal_STFaturamento) Fiscal_STFaturamento, " & _
"isnull(Percentualdeicms,0) Percentualdeicms,isnull(Origemdoproduto,'1') Origemdoproduto,  isnull(modalidade_determina_bc,1) modalidade_determina_bc,isnull(Fiscal_ReducaoBaseCalcICMS,0) Fiscal_ReducaoBaseCalcICMS, isnull(aliquota_icms_st,0) aliquota_icms_st, isnull(modalidade_determina_bc_st,0) modalidade_determina_bc_st , isnull(perc_reducao_bc_st,0) perc_reducao_bc_st , isnull(perc_margem_valor_adic_st,0) perc_margem_valor_adic_st, isnull(vBCSTRet,0) vBCSTRet, isnull(vICMSSTRet,0) vICMSSTRet ,isnull(icms_sn_101_aliqaplic,0) icms_sn_101_aliqaplic, isnull(icms_sn_101_vlrcred ,0) icms_sn_101_vlrcred from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where cp.codigo=" & nIG_ChaveUnica

Set NFE_ConsultarProduto_PeloSequencial = getDaoNFE.GerarResultSet(cSQL)

Exit Function
skdjskdj:
MsgBox Err.Description & " - CarregarDadosNFe_UI_Transp"
End Function

Function NFe_GerarChaveDeAcesso(nCodigoNFE As Double) As String
On Error GoTo jasdksjak
Dim cChaveDeAcesso As String
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("SELECT     Nfe_IDE.UFFatorGerador, Nfe_IDE.Emissao, NFE_Emit.CNPJ, Nfe_IDE.Modelo, Nfe_IDE.Serie, Nfe_IDE.NumeroNotaFiscal, Nfe_IDE.TipoEmissaoNFE," & _
                      "Nfe_IDE.NumeroNotaSistema " & _
                      "FROM         Nfe_IDE INNER JOIN " & _
                      "NFE_Emit ON Nfe_IDE.CodigoNFE = NFE_Emit.CodigoNFE " & _
                      "WHERE NFE_IDE.CODIGONFE=" & nCodigoNFE)
                      
                      
                      
With rstTmp
     If .AbsolutePosition > 0 Then
            If .Fields("NumeroNotaSistema").Value = 0 Then
                
                NFe_GerarChaveDeAcesso = ""
                Exit Function
            End If
            
        
            cChaveDeAcesso = .Fields("UfFatorGerador").Value & _
            Format(.Fields("emissao").Value, "YYMM") & _
            RetornarSomenteNumeros(.Fields("CNPJ").Value) & _
            Format(.Fields("modelo").Value, "00") & _
            Format(.Fields("serie").Value, "000") & _
            Format(.Fields("NumeroNotaFiscal").Value, "000000000") & _
            .Fields("TipoEmissaoNFE").Value & _
            Left(Format(.Fields("NumeroNotaSistema").Value, "00000000"), 8)
            
            cChaveDeAcesso = cChaveDeAcesso
            
     End If
End With
NFe_GerarChaveDeAcesso = cChaveDeAcesso


Exit Function
jasdksjak:
MsgBox Err.Description & " - NFe_GerarChaveDeAcesso"
End Function

Function NFe_GravarChaveDeAcesso(nCodigoNFE As Double, nNumeroNotaSistema As Double) As String
On Error GoTo skdjskj
Dim cChaveDeAcesso As String
Dim cDigitoVerificador As String

cChaveDeAcesso = NFe_GerarChaveDeAcesso(nCodigoNFE)

If cChaveDeAcesso = "" Then Exit Function

cDigitoVerificador = DigitoVerificador11(cChaveDeAcesso)

cChaveDeAcesso = "NFe" & cChaveDeAcesso & cDigitoVerificador

'MsgBox cChaveDeAcesso


If getDaoNFE.ExecutaSQL("update nfe_ide set digitoverificador='" & cDigitoVerificador & "', chavedeacesso='" & cChaveDeAcesso & "',numeronotasistema=" & nNumeroNotaSistema & " where codigonfe=" & nCodigoNFE) Then
   NFe_GravarChaveDeAcesso = cChaveDeAcesso
End If

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Public Function NFE_GravarDadosProtocolo(nCodigoNFE As Double, cProtoloco As String, dDataRec As Date, cMensagem As String) As Boolean
On Error GoTo dkjskjdk

'If getDaoNFE.IniciarTransaction Then
   If NFE_GravarDadosProtocolo_Acao(nCodigoNFE, cProtoloco, dDataRec, cMensagem) Then
 '      getDaoNFE.GravarTransacao
       NFE_GravarDadosProtocolo = True
  ' Else
  '     getDaoNFE.DefazerTransacao
   End If
'End If
      
Exit Function
dkjskjdk:
MsgBox Err.Description & " - NFe_GravarChaveDeAcesso"
End Function
Public Function NFE_GravarDadosProtocolo_Acao(nCodigoNFE As Double, cProtoloco As String, dDataRec As Date, cMensagem As String) As Boolean
On Error GoTo dkjskjdk

Dim cSQL As String


cSQL = "update NFE_Ide set Protocolo='" & cProtoloco & "',DataRec='" & Format(dDataRec, "mm/dd/yy hh:mm:ss") & "',Mensagem='" & cMensagem & "' where CodigoNFE = " & nCodigoNFE

NFE_GravarDadosProtocolo_Acao = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
dkjskjdk:
MsgBox Err.Description
End Function


Function Nfe_PegarDescontosDasVendas(nCodigoNFE As Double, nCodigoOrcamento As Double, Optional bUnificacao As Boolean) As Currency
On Error GoTo kksjk
Dim nValorDescontoNota  As Currency
Dim rstTmp As New ADODB.Recordset

If bUnificacao Then
    Set rstTmp = getDaoNFE.GerarResultSet("select isnull(desconto,0) Desconto from dadosorc where codigo in (" & _
"select n.nota from dadosunificacao d " & _
"    inner join notasunificadas n " & _
    "  on  N.docgerado = d.docgerado " & _
    "where d.notaprincipal=" & nCodigoOrcamento & ")")

Else
    Set rstTmp = getDaoNFE.GerarResultSet("select isnull(desconto,0) Desconto from dadosorc where codigo in (select NumeroNotaSistema from Nfe_IDe where CodigoNFe=" & nCodigoNFE & ")")
End If
With rstTmp
     If .AbsolutePosition > 0 Then
        .MoveFirst
        While Not .EOF
                nValorDescontoNota = nValorDescontoNota + .Fields("desconto").Value
                .MoveNext
        Wend
     End If
End With

Set rstTmp = getDaoNFE.GerarResultSet("select isnull(descatacado,0) descatacado from dadosorc where codigo in (select NumeroNotaSistema from Nfe_IDe where CodigoNFe=" & nCodigoNFE & ")")

nValorDescontoNota = nValorDescontoNota - rstTmp.Fields("descatacado").Value

'nValorDescontoNota = getDaoNFE.GerarResultSet("select isnull(desconto,0) Desconto from dadosorc where codigo in (select NumeroNotaSistema from Nfe_IDe where CodigoNFe=" & rstNfe_IDE.Fields("codigonfe").Value & ")").Fields("Desconto").Value

Nfe_PegarDescontosDasVendas = nValorDescontoNota

Exit Function
kksjk:
MsgBox Err.Description & " - Nfe_PegarDescontosDasVendas"


End Function

Function NFe_VerificarSeNotaNaoEstaEmUmNFeUnificada(nCodigoNota As Double, Optional nCodigoUnificacao As Double) As Double
On Error GoTo kksjk
'Dim NFe_VerificarSeNotaNaoEstaEmUmNFeUnificada As double

Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
cSQL = "select nu.docgerado " & _
    "from notasunificadas nu " & _
        "inner join dadosunificacao du " & _
            "on nu.docgerado=du.docgerado " & _
        "inner join nfe_ide ide " & _
        "    on ide.numeronotasistema=du.notaprincipal " & _
    "Where nu.nota = " & nCodigoNota & " and ide.tiponfe='U'"

Set rstTmp = getDaoNFE.GerarResultSet(cSQL)
    
If rstTmp.RecordCount > 0 Then
    NFe_VerificarSeNotaNaoEstaEmUmNFeUnificada = rstTmp.Fields("docgerado").Value
End If


Exit Function
kksjk:
MsgBox Err.Description & " - NFe_VerificarSeNotaNaoEstaEmUmNFeUnificada"

End Function

Function NFe_VerificarListaNotasUnificacao(nCodigoUnificacao As Double) As ADODB.Recordset
On Error GoTo kksjk
'Dim NFe_VerificarSeNotaNaoEstaEmUmNFeUnificada As double

Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
cSQL = "select nu.nota " & _
    "from notasunificadas nu " & _
        "inner join dadosunificacao du " & _
            "on nu.docgerado=du.docgerado " & _
    "Where nu.docgerado = " & nCodigoUnificacao

Set rstTmp = getDaoNFE.GerarResultSet(cSQL)
    
'If rstTmp.RecordCount > 0 Then
Set NFe_VerificarListaNotasUnificacao = rstTmp
'End If

Exit Function
kksjk:
MsgBox Err.Description & " - NFe_VerificarListaNotasUnificacao"

End Function

Function BuscarCampoNoRstSemError(rstTmp As ADODB.Recordset, cCampo As String) As String
On Error GoTo sdjskdjk

For i = 0 To rstTmp.Fields.Count - 1
    If rstTmp(i).name = cCampo Then
       BuscarCampoNoRstSemError = rstTmp(cCampo).Value
       Exit Function
    End If
Next


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

