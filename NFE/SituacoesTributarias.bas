Attribute VB_Name = "Module1"
Function NFE_ICMS_Consultar(nCodigoProdutoNFe As Double, nRegimeTrib As Integer, cSituacaoTrib As String) As ADODB.Recordset
On Error GoTo fjdfkjk
Dim rtsTmp As New ADODB.Recordset
If nRegimeTrib = 1 And cSituacaoTrib = "00" Then
   Set rtsTmp = getDaoNFE.Gerar_ResultSet_Editaval("select * from NFE_PROD_ICMS_00 where CodigoNFEProduto=" & nCodigoProdutoNFe, adOpenStatic, adLockBatchOptimistic)
End If

Set NFE_ICMS_Consultar = rtsTmp

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Consultar"
End Function
Function NFE_IPI_Consultar(nCodigoProdutoNFe As Double) As ADODB.Recordset
On Error GoTo fjdfkjk

Set NFE_IPI_Consultar = getDaoNFE.Gerar_ResultSet_Editaval("select * from nfe_prod_ipi where CodigoNFEProduto=" & nCodigoProdutoNFe, adOpenStatic, adLockOptimistic)


Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_IPI_Consultar"
End Function
Function NFE_IPI_Calcular(rstDadosNFE_Prod As ADODB.Recordset, bNaoIncidente As Boolean) As Boolean
On Error GoTo fjdfkjk

Dim nValorIpi As Currency

getDaoNFE.ExecutaSQL "delete from NFE_PROD_IPI where CodigoNFEProduto=" & rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value
   

If rstDadosNFE_Prod.Fields("SituacaoIPI").Value = "00" Or _
   rstDadosNFE_Prod.Fields("SituacaoIPI").Value = "49" Or _
   rstDadosNFE_Prod.Fields("SituacaoIPI").Value = "50" Or _
   rstDadosNFE_Prod.Fields("SituacaoIPI").Value = "99" And bNaoIncidente = False Then
   Dim cSQL As String
   Dim rstTmp As New ADODB.Recordset
   Dim nBaseCalcIPI As Currency
   Dim nPercIPI As Currency
   
   nPercIPI = rstDadosNFE_Prod.Fields("AliquotaIPI").Value
   
   nBaseCalcIPI = rstDadosNFE_Prod.Fields("total").Value
   
   Set rstTmp = getDaoNFE.GerarResultSet("select cp.clEnq, cp.cEnq, cp.CNPJProd, cp.cSelo, cp.qSelo from cadproduto cp where cp.codigo=" & rstDadosNFE_Prod.Fields("CodigoProduto").Value)
          
   nValorIpi = Round2(nBaseCalcIPI * (nPercIPI / 100), 2)
   

   
   cSQL = "INSERT INTO NFE_PROD_IPI" & _
          "(CodigoNFeProdutoIPI, CodigoNFEProduto,  clEnq, cEnq, CNPJProd, cSelo, qSelo, CST, vBC, pIPI,  vIPI)" & _
          " values (" & _
          GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_IPI") & ", " & _
          rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value & _
          ",'" & TratarNulo(rstTmp.Fields("clEnq").Value, "") & _
          "','" & TratarNulo(rstTmp.Fields("cEnq").Value, "") & _
          "','" & TratarNulo(rstTmp.Fields("CNPJProd").Value, "") & _
          "','" & TratarNulo(rstTmp.Fields("cSelo").Value, "") & _
          "','" & TratarNulo(rstTmp.Fields("qSelo").Value, "") & _
          "','" & rstDadosNFE_Prod.Fields("SituacaoIPI").Value & _
          "', " & TirarVirgulaColocaPonto_Numero(nBaseCalcIPI) & _
          ", " & TirarVirgulaColocaPonto_Numero(nPercIPI) & _
          ", " & TirarVirgulaColocaPonto_Numero(nValorIpi) & ") "
          
   rstDadosNFE_Prod.Fields("ValorIPI").Value = nValorIpi
   rstDadosNFE_Prod.UpdateBatch adAffectAllChapters
          
   NFE_IPI_Calcular = getDaoNFE.ExecutaSQL(cSQL)
     
   
End If


NFE_IPI_Calcular = True

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_IPI_Calcular"
End Function
Function NFE_PIS_Calcular(rstDadosNFE_Prod As ADODB.Recordset, Quantidade As Currency, bNaoIncidente As Boolean) As Boolean
On Error GoTo fjdfkjk
Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
Dim nBaseCalcPIS As Currency
Dim nPercPIS As Currency
Dim nValorPIS As Currency
Dim nQTPIS As Currency
Dim cST As Integer

cST = CInt(rstDadosNFE_Prod.Fields("pis_cst").Value)
If cST <> 0 And bNaoIncidente = False Then
    If cST = 999 Then
       cST = 0
    End If
    If cST < 4 Or cST > 9 Then
        nPercPIS = rstDadosNFE_Prod.Fields("pis_aliquota").Value
        
        nBaseCalcPIS = rstDadosNFE_Prod.Fields("total").Value
               
        nValorPIS = Round2(nBaseCalcPIS * (nPercPIS / 100), 2)
        If cST = "3" Then
            nQTPIS = Quantidade
        End If
    End If
    
    getDaoNFE.ExecutaSQL "delete from NFE_PROD_PIS where  CodigoNFEProduto=" & rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value
    
    cSQL = "INSERT INTO NFE_PROD_PIS" & _
           "(id, CodigoNFEProduto,  CST, vBC, pPIS,  vPIS,qBCProd)" & _
           " values (" & _
           GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_PIS") & ", " & _
           rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value & _
           "," & cST & _
           ", " & TirarVirgulaColocaPonto_Numero(nBaseCalcPIS) & _
           ", " & TirarVirgulaColocaPonto_Numero(nPercPIS) & _
           ", " & TirarVirgulaColocaPonto_Numero(nValorPIS) & _
           ", " & TirarVirgulaColocaPonto_Numero(nQTPIS) & ") "
    rstDadosNFE_Prod.Fields("pis_aliquota").Value = nPercPIS
    rstDadosNFE_Prod.Fields("ValorPIS").Value = nValorPIS
    rstDadosNFE_Prod.UpdateBatch adAffectAllChapters
           
    NFE_PIS_Calcular = getDaoNFE.ExecutaSQL(cSQL)
Else
    rstDadosNFE_Prod.Fields("pis_aliquota").Value = 0
    rstDadosNFE_Prod.Fields("valorpis").Value = 0
     rstDadosNFE_Prod.Fields("pis_cst").Value = "7"
    rstDadosNFE_Prod.UpdateBatch adAffectAllChapters
    
    cSQL = "INSERT INTO NFE_PROD_PIS" & _
           "(id, CodigoNFEProduto,  CST)" & _
           " values (" & _
           GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_PIS") & ", " & _
           rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value & _
           "," & "6" & ") "
    
    NFE_PIS_Calcular = getDaoNFE.ExecutaSQL(cSQL)
End If
   


Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_PIS_Calcular"
Resume Next
End Function
Function NFE_COFINS_Calcular(rstDadosNFE_Prod As ADODB.Recordset, Quantidade As Currency, bNaoIncidente As Boolean) As Boolean
On Error GoTo fjdfkjk
Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
Dim nBaseCalcPIS As Currency
Dim nPercPIS As Currency
Dim nValorPIS As Currency
Dim nQTPIS As Currency
Dim cST As Integer

cST = CInt(rstDadosNFE_Prod.Fields("cofins_cst").Value)
If cST <> 0 And bNaoIncidente = False Then
    If cST = 999 Then
       cST = 0
    End If
    If cST < 4 Or cST > 9 Then
        nPercPIS = rstDadosNFE_Prod.Fields("cofins_aliquota").Value
        
        nBaseCalcPIS = rstDadosNFE_Prod.Fields("total").Value
               
        nValorPIS = Round2(nBaseCalcPIS * (nPercPIS / 100), 2)
        If cST = "3" Then
            nQTPIS = Quantidade
        End If
    End If
    
    getDaoNFE.ExecutaSQL "delete from NFE_PROD_COFINS where CodigoNFEProduto=" & rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value
    
    cSQL = "INSERT INTO NFE_PROD_COFINS" & _
           "(id, CodigoNFEProduto,  CST, vBC, pCOFINS,  vCOFINS,qBCProd)" & _
           " values (" & _
           GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_COFINS") & ", " & _
           rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value & _
           "," & cST & _
           ", " & TirarVirgulaColocaPonto_Numero(nBaseCalcPIS) & _
           ", " & TirarVirgulaColocaPonto_Numero(nPercPIS) & _
           ", " & TirarVirgulaColocaPonto_Numero(nValorPIS) & _
           ", " & TirarVirgulaColocaPonto_Numero(nQTPIS) & ") "
    rstDadosNFE_Prod.Fields("cofins_aliquota").Value = nPercPIS
    rstDadosNFE_Prod.Fields("ValorCOFINS").Value = nValorPIS
    rstDadosNFE_Prod.UpdateBatch adAffectAllChapters
           
    NFE_COFINS_Calcular = getDaoNFE.ExecutaSQL(cSQL)
Else
    rstDadosNFE_Prod.Fields("cofins_aliquota").Value = 0
    rstDadosNFE_Prod.Fields("valorcofins").Value = 0
    rstDadosNFE_Prod.Fields("cofins_cst").Value = 7
    rstDadosNFE_Prod.UpdateBatch adAffectAllChapters
    
     cSQL = "INSERT INTO NFE_PROD_COFINS" & _
          "(id, CodigoNFEProduto,  CST)" & _
          " values (" & _
          GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_COFINS") & ", " & _
          rstDadosNFE_Prod.Fields("CodigoNFEProduto").Value & _
          "," & "7" & ") "
    
    NFE_COFINS_Calcular = getDaoNFE.ExecutaSQL(cSQL)
End If
   


Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_COFINS_Calcular"
End Function
Function NFE_IBS_CBS_Calcular(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk
Dim nValorBaseCalc As Currency


If rstDadosProdutos!ibs_cbs_cst <> "400" And rstDadosProdutos!ibs_cbs_cst <> "410" Then

    nValorBaseCalc = NFE_IBS_CBS_CalcularBaseCalc(rstDadosProdutos)
Else
    rstDadosProdutos!pIBSUF = 0
    rstDadosProdutos!pIBSMun = 0
    rstDadosProdutos!pCBS = 0
End If

rstDadosProdutos!vIBSUF = TirarVirgulaColocaPonto_Numero(Str(Round2(nValorBaseCalc * (rstDadosProdutos!pIBSUF / 100), 2)))
rstDadosProdutos!vIBSMun = TirarVirgulaColocaPonto_Numero(Str(Round2(nValorBaseCalc * (rstDadosProdutos!pIBSMun / 100), 2)))
rstDadosProdutos!vCSB = TirarVirgulaColocaPonto_Numero(Str(Round2(nValorBaseCalc * (rstDadosProdutos!pCBS / 100), 2)))
rstDadosProdutos!vBCIBSCBS = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))

rstDadosProdutos.UpdateBatch adAffectAllChapters
NFE_IBS_CBS_Calcular = True


Exit Function
fjdfkjk:
MsgBox Err.Description
End Function
Function NFE_IBS_CBS_CalcularBaseCalc(rstDadosProdutos As ADODB.Recordset) As Currency
On Error GoTo fjdfkjk
Dim nValorBaseCalc As Currency
Dim nModalidadeDetBaseCalc As Integer, nPercentualReducaoBC As Currency, nValorProduto As Currency

nValorProduto = rstDadosProdutos.Fields("total").Value - _
                rstDadosProdutos.Fields("desconto").Value + _
                IIf(IsNull(rstDadosProdutos.Fields("frete").Value), 0, rstDadosProdutos.Fields("frete").Value) + _
                IIf(IsNull(rstDadosProdutos.Fields("seguro").Value), 0, rstDadosProdutos.Fields("seguro").Value) + _
                IIf(IsNull(rstDadosProdutos.Fields("outrasdesp").Value), 0, rstDadosProdutos.Fields("outrasdesp").Value)
 




NFE_IBS_CBS_CalcularBaseCalc = nValorProduto

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_CalcularBaseCalc"

End Function



Function NFE_ICMS_Calcular(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk
Dim rstCadastrosProduto As New ADODB.Recordset
Dim nCodigoNFEProduto As Double, nRegimetributario As Integer, cSitucaoTrib As String
Dim cCFOP As String
nCodigoNFEProduto = rstDadosProdutos.Fields("CodigoNFEProduto").Value
nRegimetributario = rstDadosProdutos.Fields("RegimeTributario").Value

Set rstCadastrosProduto = NFE_ConsultarProduto_PeloSequencial(rstDadosProdutos.Fields("codigoproduto").Value, Form1.lojaAtual.Recordset!Codigo)

cSitucaoTrib = rstDadosProdutos.Fields("SituacaoTributaria").Value
cCFOP = rstDadosProdutos.Fields("cfop").Value

    If nRegimetributario = 1 Then ' Tributação Normal

        If Not NFE_ICMS_Excluir_Normal(nCodigoNFEProduto, rstDadosProdutos.Fields("SituacaoTributaria").Value, rstDadosProdutos) Then Exit Function
        
        If Left(Trim(cCFOP), 1) = "7" Then
           cSitucaoTrib = "41"
        'Else
         '  cSitucaoTrib = TratarNulo(rstCadastrosProduto.Fields("Fiscal_STFaturamento").Value, "00")
           'rstDadosProdutos.Fields("aliqoutaicms").Value = rstCadastrosProduto.Fields("Percentualdeicms").Value
        End If

        rstDadosProdutos.Fields("SituacaoTributaria").Value = cSitucaoTrib
   
   
         NFE_ICMS_Calcular = NFE_ICMS_Calcular_Normal(nCodigoNFEProduto, cSitucaoTrib, rstDadosProdutos)
    Else

        If Not NFE_ICMS_Excluir_SimplesNacional(nCodigoNFEProduto, rstDadosProdutos.Fields("SituacaoTributaria").Value, rstDadosProdutos) Then Exit Function
        
        If Left(Trim(cCFOP), 1) = "7" Then
           cSitucaoTrib = "300"
        Else
           If rstDadosProdutos.Fields("SituacaoTributaria").Value <> "900" Then
             cSitucaoTrib = TratarNulo(rstCadastrosProduto.Fields("Fiscal_STFaturamento").Value, "00")
           End If
        End If
        'If dDaoNFE.GerarResultSet("SELECT top 1 1 FROM NFE_CFOP WHERE nome LIKE 'DEVOLU%' and codigo='" & .Fields("CFOP").Value & "'").RecordCount > 0 Then
         
        rstDadosProdutos.Fields("SituacaoTributaria").Value = cSitucaoTrib

       NFE_ICMS_Calcular = NFE_ICMS_Calcular_SimplesNacional(nCodigoNFEProduto, cSitucaoTrib, rstDadosProdutos)
End If

NFE_ICMS_Calcular = True

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Calcular"
 
End Function
Function NFE_ICMS_Calcular_SimplesNacional(nCodigoNFEProduto As Double, cSitucaoTrib As String, rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

If cSitucaoTrib = "101" Then
     NFE_ICMS_Calcular_SimplesNacional = NFE_ICMS_SN_101(rstDadosProdutos)
ElseIf cSitucaoTrib = "102" Or cSitucaoTrib = "103" Or cSitucaoTrib = "300" Or cSitucaoTrib = "400" Or cSitucaoTrib = "500" Then
    NFE_ICMS_Calcular_SimplesNacional = NFE_ICMS_SN_102(rstDadosProdutos, cSitucaoTrib)
ElseIf cSitucaoTrib = "900" Then
    NFE_ICMS_Calcular_SimplesNacional = NFE_ICMS_SN_900(rstDadosProdutos, cSitucaoTrib)
End If

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Calcular_SimplesNacional"

End Function
Function NFE_ICMS_Excluir_SimplesNacional(nCodigoNFEProduto As Double, cSitucaoTrib As String, rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

'If cSitucaoTrib = "101" Then
     NFE_ICMS_Excluir_SimplesNacional = NFE_ICMS_SN_101_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "102" Or cSitucaoTrib = "103" Or cSitucaoTrib = "300" Or cSitucaoTrib = "400" Or cSitucaoTrib = "500" Then
    NFE_ICMS_Excluir_SimplesNacional = NFE_ICMS_SN_102_Excluir(rstDadosProdutos, cSitucaoTrib)
'ElseIf cSitucaoTrib = "900" Then
   NFE_ICMS_Excluir_SimplesNacional = NFE_ICMS_SN_900_Excluir(rstDadosProdutos, cSitucaoTrib)
'End If

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Excluir_SimplesNacional"

End Function


Function NFE_ICMS_Calcular_Normal(nCodigoNFEProduto As Double, cSitucaoTrib As String, rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

If cSitucaoTrib = "00" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_00(rstDadosProdutos)
ElseIf cSitucaoTrib = "10" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_10(rstDadosProdutos)
ElseIf cSitucaoTrib = "20" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_20(rstDadosProdutos)
ElseIf cSitucaoTrib = "30" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_30(rstDadosProdutos)
ElseIf cSitucaoTrib = "40" Or cSitucaoTrib = "41" Or cSitucaoTrib = "50" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_40(rstDadosProdutos)
ElseIf cSitucaoTrib = "51" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_51(rstDadosProdutos)
ElseIf cSitucaoTrib = "60" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_60(rstDadosProdutos)
ElseIf cSitucaoTrib = "70" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_70(rstDadosProdutos)
ElseIf cSitucaoTrib = "90" Then
    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_90(rstDadosProdutos)
End If

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Calcular_Normal"

End Function
Function NFE_ICMS_Excluir_Normal(nCodigoNFEProduto As Double, cSitucaoTrib As String, rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

'If cSitucaoTrib = "00" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_00_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "10" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_10_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "20" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_20_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "30" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_30_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "40" Or cSitucaoTrib = "41" Or cSitucaoTrib = "50" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_40_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "51" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_51_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "60" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_60_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "70" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_70_Excluir(rstDadosProdutos)
'ElseIf cSitucaoTrib = "90" Then
    NFE_ICMS_Excluir_Normal = NFE_ICMS_Normal_90_Excluir(rstDadosProdutos)
'End If

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Excluir_Normal"

End Function



Function NFE_ICMS_Normal_00_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String

cSQL = "delete NFE_PROD_ICMS_00 " & _
      "where CodigoNFEProduto=" & rstDadosProdutos.Fields("CodigoNFEProduto").Value

NFE_ICMS_Normal_00_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " -NFE_ICMS_Normal_00_Excluir"
 

End Function

Function NFE_ICMS_Normal_00(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency

nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)

nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)

'nValorImposto = CCur(Truncamento(nValorImposto))

rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))
rstDadosProdutos.UpdateBatch adAffectCurrent

cSQL = "INSERT INTO NFE_PROD_ICMS_00 " & _
      "(CodigoNFEICMS00, CodigoNFEProduto, Origem, ModalidadeCalcBC, BCICMS, AliquotaICMS, ValorICMS) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_00") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("AliqoutaICMS").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & ")"

NFE_ICMS_Normal_00 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " -NFE_ICMS_Normal_00"
 
End Function
Function NFE_ICMS_Normal_10(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nPercICms As Currency
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency
Dim nValorBaseCalc_ST As Currency
Dim nValorImposto_ST As Currency
Dim nPercImposto_ST As Currency

nPercICms = rstDadosProdutos.Fields("AliqoutaICMS").Value
nValorBaseCalc = rstDadosProdutos.Fields("BaseCalcICMS").Value
nValorImposto = rstDadosProdutos.Fields("ValorICMS").Value

nValorBaseCalc_ST = rstDadosProdutos.Fields("BaseCalcICMS_ST").Value
nValorImposto_ST = rstDadosProdutos.Fields("ValorICMS_ST").Value
nPercImposto_ST = rstDadosProdutos.Fields("AliquotaICMS_ST").Value


'rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
'rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))

'rstDadosProdutos.Fields("BaseCalcICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc_ST))
'rstDadosProdutos.Fields("ValorICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto_ST))
'rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value = "0"

rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_10 " & _
      "(CodigoNFEICMS10, CodigoNFEProduto, Origem, ModalidadeCalcBC, BCICMS, AliquotaICMS, ValorICMS,modBCST,pMVAST,pRedBCST,vBCST,pICMSST,vICMSST) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_10") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(nPercICms) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_margem_valor_adic_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_reducao_bc_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorBaseCalc_ST) & _
      "," & TirarVirgulaColocaPonto_Numero(nPercImposto_ST) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorImposto_ST) & _
      ")"

NFE_ICMS_Normal_10 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " -NFE_ICMS_Normal_10"

End Function
Function NFE_ICMS_Normal_10_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String

rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "delete  NFE_PROD_ICMS_10 " & _
      "where CodigoNFEProduto=" & rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_Normal_10_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_10_Excluir"

End Function


Function NFE_ICMS_Normal_20_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String

cSQL = "delete NFE_PROD_ICMS_20 " & _
      "where CodigoNFEProduto=" & rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_Normal_20_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_20_Excluir"

End Function
Function NFE_ICMS_Normal_20(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency


nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)
nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)

rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))


rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_20 " & _
      "(CodigoNFEICMS20, CodigoNFEProduto, Origem, ModalidadeCalcBC, BCICMS, AliquotaICMS, ValorICMS,pRedBC) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_20") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("AliqoutaICMS").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("PercentualReducaoBC").Value) & _
      ")"

NFE_ICMS_Normal_20 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_20"

End Function
Function NFE_ICMS_Normal_30_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk
Dim cSQL As String

cSQL = "DELETE  NFE_PROD_ICMS_30 " & _
      " WHERE CodigoNFEProduto=" & _
       rstDadosProdutos.Fields("CodigoNFEProduto").Value


NFE_ICMS_Normal_30_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_30_Excluir"

End Function



Function NFE_ICMS_Normal_30(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nPercICms As Currency
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency
Dim nValorBaseCalc_ST As Currency
Dim nValorImposto_ST As Currency
Dim nPercImposto_ST As Currency

nPercICms = rstDadosProdutos.Fields("AliqoutaICMS").Value
nValorBaseCalc = rstDadosProdutos.Fields("BaseCalcICMS").Value
nValorImposto = rstDadosProdutos.Fields("ValorICMS").Value

nValorBaseCalc_ST = rstDadosProdutos.Fields("BaseCalcICMS_ST").Value
nValorImposto_ST = rstDadosProdutos.Fields("ValorICMS_ST").Value
nPercImposto_ST = rstDadosProdutos.Fields("AliquotaICMS_ST").Value



'nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)
'nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)'

'nValorBaseCalc_ST = NFE_ICMS_CalcularBaseCalc_ST(rstDadosProdutos)
'nValorImposto_ST = Round2(nValorBaseCalc_ST * (rstDadosProdutos.Fields("AliquotaICMS_ST").Value) / 100, 2)

'rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
'rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))

'rstDadosProdutos.Fields("BaseCalcICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc_ST))
'rstDadosProdutos.Fields("ValorICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto_ST))
'rstDadosProdutos.Fields("ModalidadeBaseCalc_ST").Value = IIf(IsNull(rstDadosProdutos.Fields("ModalidadeBaseCalc_ST").Value), "0", rstDadosProdutos.Fields("ModalidadeBaseCalc_ST").Value)

rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_30 " & _
      "(CodigoNFEICMS30, CodigoNFEProduto, Origem, modBCST,pMVAST,pRedBCST,vBCST,pICMSST,vICMSST) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_30") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_margem_valor_adic_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_reducao_bc_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorBaseCalc_ST) & _
      "," & TirarVirgulaColocaPonto_Numero(nPercImposto_ST) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorImposto_ST) & _
      ")"

NFE_ICMS_Normal_30 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_30"

End Function
Function NFE_ICMS_Normal_40_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
 
cSQL = "delete NFE_PROD_ICMS_40_41_50 " & _
      "where CodigoNFEProduto=" & _
      rstDadosProdutos.Fields("CodigoNFEProduto").Value

NFE_ICMS_Normal_40_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_40_Excluir"

End Function
Function NFE_ICMS_Normal_40(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String

rstDadosProdutos.Fields("BaseCalcICMS").Value = 0
rstDadosProdutos.Fields("ValorICMS").Value = 0
rstDadosProdutos.Fields("BaseCalcICMS_ST").Value = 0
rstDadosProdutos.Fields("ValorICMS_ST").Value = 0
rstDadosProdutos.Fields("aliqoutaicms").Value = 0

rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_40_41_50 " & _
      "(CodigoNFEICMS_40_41_50, CodigoNFEProduto, Origem, CST) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_40_41_50") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("SituacaoTributaria").Value & _
      ")"

NFE_ICMS_Normal_40 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_40"

End Function

Function NFE_ICMS_Normal_70_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk
Dim cSQL As String

cSQL = "delete NFE_PROD_ICMS_70 " & _
      "where CodigoNFEProduto=" & _
      rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_Normal_70_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_70_Excluir"

End Function



Function NFE_ICMS_Normal_70(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency
Dim nValorBaseCalc_ST As Currency
Dim nValorImposto_ST As Currency


nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)
nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)

nValorBaseCalc_ST = NFE_ICMS_CalcularBaseCalc_ST(rstDadosProdutos)
nValorImposto_ST = Round2(nValorBaseCalc_ST * (rstDadosProdutos.Fields("AliquotaICMS_ST").Value) / 100, 2)

rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))

rstDadosProdutos.Fields("BaseCalcICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc_ST))
rstDadosProdutos.Fields("ValorICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto_ST))


rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_70 " & _
      "(CodigoNFEICMS70, CodigoNFEProduto, Origem, ModalidadeCalcBC, pRedBC,BCICMS, AliquotaICMS, ValorICMS,modBCST,pMVAST,pRedBCST,vBCST,pICMSST,vICMSST) " & _
      "VALUES (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_70") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & rstDadosProdutos.Fields("PercentualReducaoBC").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("AliqoutaICMS").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_margem_valor_adic_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_reducao_bc_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorBaseCalc_ST) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("AliquotaICMS_ST").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorImposto_ST) & _
      ")"

NFE_ICMS_Normal_70 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_70"

End Function

Function NFE_ICMS_Normal_90_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk


Dim cSQL As String

cSQL = "delete NFE_PROD_ICMS_90 " & _
      "where CodigoNFEProduto=" & _
      rstDadosProdutos.Fields("CodigoNFEProduto").Value

NFE_ICMS_Normal_90_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description

End Function


Function NFE_ICMS_Normal_90(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency
Dim nValorBaseCalc_ST As Currency
Dim nValorImposto_ST As Currency


nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)
nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)

nValorBaseCalc_ST = NFE_ICMS_CalcularBaseCalc_ST(rstDadosProdutos)
nValorImposto_ST = Round2(nValorBaseCalc_ST * (rstDadosProdutos.Fields("AliquotaICMS_ST").Value) / 100, 2)

rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))

rstDadosProdutos.Fields("BaseCalcICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc_ST))
rstDadosProdutos.Fields("ValorICMS_ST").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto_ST))


rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_90 " & _
      "(CodigoNFEICMS90, CodigoNFEProduto, Origem, ModalidadeCalcBC, pRedBC,BCICMS, AliquotaICMS, ValorICMS,modBCST,pMVAST,pRedBCST,vBCST,pICMSST,vICMSST) " & _
      "VALUES (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_90") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & rstDadosProdutos.Fields("PercentualReducaoBC").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("AliqoutaICMS").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_margem_valor_adic_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("perc_reducao_bc_st").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorBaseCalc_ST) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("AliquotaICMS_ST").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(nValorImposto_ST) & _
      ")"

NFE_ICMS_Normal_90 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_90"

End Function
Function NFE_ICMS_Normal_51_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency
 

cSQL = "delete NFE_PROD_ICMS_51 " & _
      "where CodigoNFEProduto=" & _
       rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_Normal_51_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_51_Excluir"

End Function
Function NFE_ICMS_Normal_51(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency

nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)
nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)

rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))

rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_51 " & _
      "(CodigoNFEICMS51, CodigoNFEProduto, Origem, ModalidadeCalcBC, BCICMS, AliquotaICMS, ValorICMS,pRedBC) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_51") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("AliqoutaICMS").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("PercentualReducaoBC").Value) & _
      ")"

NFE_ICMS_Normal_51 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_51"

End Function


Function NFE_ICMS_Normal_60(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency


rstDadosProdutos.Fields("BaseCalcICMS").Value = 0
rstDadosProdutos.Fields("ValorICMS").Value = 0
rstDadosProdutos.Fields("BaseCalcICMS_ST").Value = 0
'rstDadosProdutos.Fields("pST").Value = 0
rstDadosProdutos.Fields("ValorICMS_ST").Value = 0

rstDadosProdutos.UpdateBatch adAffectAllChapters

cSQL = "INSERT INTO NFE_PROD_ICMS_60 " & _
      "(CodigoNFEICMS60, CodigoNFEProduto, Origem, vBCSTRet,vICMSSTRet,pST) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_60") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("vBCSTRet").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("vICMSSTRet").Value) & _
    "," & TirarVirgulaColocaPonto_Numero(0) & _
      ")"

NFE_ICMS_Normal_60 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_60"

End Function

Function NFE_ICMS_Normal_60_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
 
cSQL = "delete NFE_PROD_ICMS_60 " & _
      "where CodigoNFEProduto=" & _
       rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_Normal_60_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Normal_60_Excluir"

End Function
Function NFE_ICMS_Difal(nCodigoNFE As Double) As ADODB.Recordset
On Error GoTo fjdfkjk

Dim SQL As String
Dim rstTmp As New ADODB.Recordset
SQL = "select sum( " & _
    " Round2(cast(isnull(nfe.valoricms,0) - Round2(isnull(nfe.basecalcicms,0) *  isnull(aliq_uf.percentual/100,0),2) as float) * (case year(getdate()) " & _
    "        when 2016 then cast(0.40 as float) " & _
    "        when 2017 then cast(0.60 as float) " & _
    "        when 2018 then cast(0.80 as float) " & _
    "        else 100 " & _
    "    End " & _
    "),2)) vICMSUFDest, " & _
    "sum(Round2(cast(isnull(nfe.valoricms,0) - Round2(isnull(nfe.basecalcicms,0) *  isnull(aliq_uf.percentual/100,0),2) as float) * (case year(getdate()) " & _
    "        when 2016 then cast(0.60 as float) " & _
    "        when 2017 then cast(0.40 as float) " & _
    "        when 2018 then cast(0.20 as float) " & _
    "        else 0  " & _
    "     End " & _
    "),2)) vICMSUFRemet , " & _
    "sum(Round2(cast(nfe.basecalcicms as float)  * cast(0.02 as float),2)) vFCPUFDest " & _
    "from nfe_prod nfe with(nolock) " & _
        "inner join nfe_dest dest with(nolock)" & _
            "on dest.codigonfe=nfe.codigonfe " & _
        "inner join itensgradeproduto ig with(nolock) " & _
            "on ig.chaveunica=nfe.codigoproduto  " & _
        "inner join cadproduto cp with(nolock) " & _
            "on cp.chaveunica=ig.codigo " & _
        "inner join aliquotas aliq with(nolock) " & _
            "on nfe.aliqoutaicms=aliq.icms "
SQL = SQL & _
        "inner join aliquotas_uf aliq_uf " & _
            "on aliq_uf.codigoaliquota=aliq.codigo and dest.uf=aliq_uf.uf " & _
        "inner join nfe_emit emit " & _
            "on emit.codigonfe = dest.codigonfe and emit.codigonfe =nfe.codigonfe " & _
    "where dest.tipodocid='CPF' and isnull(dest.uf,'') <> isnull(emit.uf,'') and nfe.codigonfe=" & nCodigoNFE
    
Set rstTmp = getDaoNFE.GerarResultSet(SQL)

Set NFE_ICMS_Difal = rstTmp

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_Difal"

End Function

Function NFE_ICMS_AcumularTotais(rstNfe_Totais As ADODB.Recordset, nCodigoNFE As Double, CodigoVenda As Double) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
Dim rstTmpDIFAL As New ADODB.Recordset
Dim nValorDescontoNota As Currency

nValorDescontoNota = getDaoNFE.GerarResultSet("select isnull(desconto,0) Desconto from dadosorc where codigo in (select NumeroNotaSistema from Nfe_IDe where CodigoNFe=" & nCodigoNFE & ")").Fields("Desconto").Value
Dim cQueryTotal As String
cQueryTotal = "select isnull(sum(vICMSUFDest),0) vICMSUFDest ,isnull(sum(vICMSUFRemet),0) vICMSUFRemet," & _
"isnull(sum(vFCPUFDest),0) vFCPUFDest, isnull(sum(Total),0) Total, isnull(sum(BaseCalcICMS),0) BaseCalcICMS, " & _
"isnull(sum(ValorICMS),0) ValorICMS, isnull(sum(BaseCalcICMS_ST),0) BaseCalcICMS_ST, isnull(sum(ValorICMS_ST),0) ValorICMSST, " & _
" isnull(sum(outrasdesp),0) outrasdesp,isnull(sum(desconto),0) desconto,isnull(sum(seguro),0) seguro,isnull(sum(frete),0) frete ," & _
"isnull(sum(valoripi),0) valoripi, isnull(sum(vTotTrib),0) vTotTrib, sum(isnull(valorpis,0)) valorpis , " & _
"sum(isnull(valorcofins,0)) valorcofins, " & _
" sum(isnull(vIBSUF,0)) vIBSUF , sum(isnull(vIBSMun,0)) vIBSMun , sum(isnull(vCSB,0)) vCSB , sum(isnull(vBCIBSCBS,0)) vBCIBSCBS  from nfe_prod with(nolock) where CodigoNFe=" & nCodigoNFE

Set rstTmp = getDaoNFE.GerarResultSet(cQueryTotal)

With rstTmp
     If .RecordCount > 0 Then
        Dim nTotalNFE As Currency
        Dim ImpostoNaNota As Currency
        Dim vICMSUFDest As Currency
        Dim vICMSUFRemet As Currency
        Dim vFCPUFDest As Currency
        Dim vBCIBSCBS As Currency
        Dim vIBSUF As Currency
        Dim vIBSMun As Currency
        Dim vIBS As Currency
        Dim vCBS As Currency
        
        Set dDaoImposto = getDaoNFE()
        
        ImpostoNaNota = Imposto_Calcular(CodigoVenda)
        
        nTotalNFE = Round2(rstTmp.Fields("Total").Value, 2) + _
                    CDbl(TratarNulo(Round2(rstTmp.Fields("valoripi").Value, 2), "0")) + _
                    CDbl(TratarNulo(Round2(rstTmp.Fields("seguro").Value, 2), "0")) + _
                    CDbl(TratarNulo(Round2(rstTmp.Fields("frete").Value, 2), "0")) + _
                     CDbl(TratarNulo(Round2(rstTmp.Fields("ValorICMSST").Value, 2), "0")) + _
                    CDbl(TratarNulo(Round2(rstTmp.Fields("outrasdesp").Value, 2), "0"))
        
        
        
        
        
        If Not getDaoNFE.ExecutaSQL("delete from NFE_IDE_TOTAIS where codigonfe=" & nCodigoNFE) Then Exit Function
        
        cSQL = "INSERT INTO NFE_IDE_TOTAIS (CodigoNFETotais, CodigoNFE, vBC, vICMS, vBCST, vST, vProd, vNF,vFrete,vSeg,vDesc,vOutro,vIPI,vTotTrib,vpis,vcofins,vICMSUFDest,vICMSUFRemet,vFCPUFDest,vFCP,vFCPST,vFCPSTRet,vIPIDevol,vBCIBSCBS,vIBSUF, vIBSMun,vIBS,vCBS)" & _
                "values (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_00") & ", " & nCodigoNFE & ", " & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("BaseCalcICMS").Value) & ", " & TirarVirgulaColocaPonto_Numero(rstTmp.Fields("ValorICMS").Value) & _
                ", " & Replace(rstTmp.Fields("BaseCalcICMS_ST").Value, ",", ".") & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("ValorICMSST").Value) & ", " & TirarVirgulaColocaPonto_Numero(Round2(rstTmp.Fields("Total").Value, 2)) & _
                ", " & TirarVirgulaColocaPonto_Numero(nTotalNFE - rstTmp.Fields("desconto").Value) & "," & TirarVirgulaColocaPonto_Numero(rstTmp.Fields("frete").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("seguro").Value) & "," & TirarVirgulaColocaPonto_Numero(rstTmp.Fields("desconto").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("outrasdesp").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("valoripi").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vTotTrib").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("valorpis").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("valorcofins").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vICMSUFDest").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vICMSUFRemet").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vFCPUFDest").Value) & ",0,0,0,0," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vBCIBSCBS").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vIBSUF").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vIBSMun").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vIBSUF").Value + rstTmp.Fields("vIBSMun").Value) & "," & _
                TirarVirgulaColocaPonto_Numero(rstTmp.Fields("vCSB").Value) & _
                ")"
          
     End If
End With

If Not getDaoNFE.ExecutaSQL(cSQL) Then Exit Function

Set rstNfe_Totais = getDaoNFE.Gerar_ResultSet_Editaval("SELECT * FROM NFE_IDE_TOTAIS WHERE CODIGONFE=" & nCodigoNFE, adOpenStatic, adLockBatchOptimistic)

NFE_ICMS_AcumularTotais = True

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_AcumularTotais"

End Function



Function NFE_ICMS_CalcularBaseCalc(rstDadosProdutos As ADODB.Recordset) As Currency
On Error GoTo fjdfkjk
Dim nValorBaseCalc As Currency
Dim nModalidadeDetBaseCalc As Integer, nPercentualReducaoBC As Currency, nValorProduto As Currency

nModalidadeDetBaseCalc = rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value
nPercentualReducaoBC = rstDadosProdutos.Fields("PercentualReducaoBC").Value
nValorProduto = rstDadosProdutos.Fields("total").Value - _
                rstDadosProdutos.Fields("desconto").Value + _
                IIf(IsNull(rstDadosProdutos.Fields("frete").Value), 0, rstDadosProdutos.Fields("frete").Value) + _
                IIf(IsNull(rstDadosProdutos.Fields("seguro").Value), 0, rstDadosProdutos.Fields("seguro").Value) + _
                IIf(IsNull(rstDadosProdutos.Fields("outrasdesp").Value), 0, rstDadosProdutos.Fields("outrasdesp").Value)
 
                
 
                
 


If nModalidadeDetBaseCalc = 0 Then  ' MVA

ElseIf nModalidadeDetBaseCalc = 1 Then  ' Pauta (Valor)
       If nPercentualReducaoBC > 0 Then
          nValorBaseCalc = nValorProduto - Round2(nValorProduto * nPercentualReducaoBC / 100, 2)
       Else
          nValorBaseCalc = nValorProduto
       End If
ElseIf nModalidadeDetBaseCalc = 2 Then  ' Preço Tabelado Máximo

ElseIf nModalidadeDetBaseCalc = 3 Then  ' Valor da Operação

End If

NFE_ICMS_CalcularBaseCalc = nValorBaseCalc

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_CalcularBaseCalc"

End Function
Function NFE_ICMS_CalcularBaseCalc_ST(rstDadosProdutos As ADODB.Recordset) As Currency
On Error GoTo fjdfkjk
Dim nValorBaseCalc As Currency
Dim nModalidadeDetBaseCalc As Integer, nPercentualReducaoBC As Currency, nValorProduto As Currency

nModalidadeDetBaseCalc = rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value
nPercentualReducaoBC = rstDadosProdutos.Fields("perc_reducao_bc_st").Value
nValorProduto = rstDadosProdutos.Fields("total").Value


If nModalidadeDetBaseCalc = 0 Then  ' MVA

ElseIf nModalidadeDetBaseCalc = 1 Or nModalidadeDetBaseCalc = 2 Or nModalidadeDetBaseCalc = 3 Or nModalidadeDetBaseCalc = 5 Then      ' Pauta (Valor)
       If nPercentualReducaoBC > 0 Then
          nValorBaseCalc = nValorProduto - Round2(nValorProduto * nPercentualReducaoBC / 100, 2)
       Else
          nValorBaseCalc = nValorProduto
       End If
End If

NFE_ICMS_CalcularBaseCalc_ST = nValorBaseCalc

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_CalcularBaseCalc_ST"

End Function


Function NFE_ICMS_SN_101(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nicms_sn_101_aliqaplic As Currency
Dim nicms_sn_101_vlrcred As Currency

nicms_sn_101_aliqaplic = rstDadosProdutos.Fields("icms_sn_101_aliqaplic").Value

nicms_sn_101_vlrcred = rstDadosProdutos.Fields("icms_sn_101_vlrcred").Value

rstDadosProdutos.Fields("AliqoutaICMS").Value = TirarVirgulaColocaPonto_Numero(Str(0))
rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))
rstDadosProdutos.UpdateBatch adAffectCurrent



cSQL = "INSERT INTO NFE_PROD_ICMS_SN_101 " & _
      "(CodigoNFe_ICMS_SN_101, CodigoNFEProduto, orig, pCredSN, vCredICMSSN) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_SN_101") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("icms_sn_101_aliqaplic").Value) & _
      "," & TirarVirgulaColocaPonto_Numero(rstDadosProdutos.Fields("icms_sn_101_vlrcred").Value) & _
       ")"

NFE_ICMS_SN_101 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_SN_101"

End Function

Function NFE_ICMS_SN_101_Excluir(rstDadosProdutos As ADODB.Recordset) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
cSQL = "delete NFE_PROD_ICMS_SN_101 " & _
      "where CodigoNFEProduto=" & _
      rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_SN_101_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_SN_101_Excluir"

End Function
Function NFE_ICMS_SN_102_Excluir(rstDadosProdutos As ADODB.Recordset, cSituacaoTrib) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String

cSQL = "delete NFE_PROD_ICMS_SN_102 " & _
      "where CodigoNFEProduto=" & _
       rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_SN_102_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_SN_102_Excluir"

End Function
Function NFE_ICMS_SN_900_Excluir(rstDadosProdutos As ADODB.Recordset, cSituacaoTrib) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String

cSQL = "delete NFE_PROD_ICMS_SN_900 " & _
      "where CodigoNFEProduto=" & _
       rstDadosProdutos.Fields("CodigoNFEProduto").Value
      
NFE_ICMS_SN_900_Excluir = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_SN_102_Excluir"

End Function


Function NFE_ICMS_SN_102(rstDadosProdutos As ADODB.Recordset, cSituacaoTrib) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String


rstDadosProdutos.Fields("AliqoutaICMS").Value = TirarVirgulaColocaPonto_Numero(Str(0))
rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))
rstDadosProdutos.UpdateBatch adAffectCurrent

cSQL = "INSERT INTO NFE_PROD_ICMS_SN_102 " & _
      "(CodigoNFe_ICMS_SN_102, CodigoNFEProduto, orig, CSOSN) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_SN_102") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & cSituacaoTrib & _
       ")"

NFE_ICMS_SN_102 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_SN_102"

End Function


Function NFE_ICMS_SN_900(rstDadosProdutos As ADODB.Recordset, cSituacaoTrib) As Boolean
On Error GoTo fjdfkjk

Dim cSQL As String
Dim nValorBaseCalc As Currency
Dim nValorImposto As Currency

Dim nValorBaseCalc_ST As Currency
Dim nValorImposto_ST As Currency
Dim nPercImposto_ST As Currency
Dim modBCSt As String

Dim nPercICms As Currency

nPercICms = rstDadosProdutos.Fields("AliqoutaICMS").Value
If IsNull(rstDadosProdutos.Fields("BaseCalcICMS").Value) Then
   nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)
   nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)
   modBCSt = "0"
Else
 nValorBaseCalc = rstDadosProdutos.Fields("BaseCalcICMS").Value
 nValorImposto = rstDadosProdutos.Fields("ValorICMS").Value
 modBCSt = rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value
End If



nValorBaseCalc_ST = CCur(TratarNulo(rstDadosProdutos.Fields("BaseCalcICMS_ST").Value, "0"))
nValorImposto_ST = CCur(TratarNulo(rstDadosProdutos.Fields("ValorICMS_ST").Value, "0"))
nPercImposto_ST = CCur(TratarNulo(rstDadosProdutos.Fields("AliquotaICMS_ST").Value, "0"))



'nValorBaseCalc = NFE_ICMS_CalcularBaseCalc(rstDadosProdutos)
'nValorImposto = Round2(nValorBaseCalc * (rstDadosProdutos.Fields("AliqoutaICMS").Value) / 100, 2)
rstDadosProdutos.Fields("ModalidadetBaseCalc_ST").Value = modBCSt
rstDadosProdutos.Fields("BaseCalcICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc))
rstDadosProdutos.Fields("ValorICMS").Value = TirarVirgulaColocaPonto_Numero(Str(nValorImposto))
rstDadosProdutos.UpdateBatch adAffectCurrent

If nValorImposto_ST = 0 Then
cSQL = "INSERT INTO NFE_PROD_ICMS_SN_900 " & _
      "(CodigoNFE_PROD_ICMS_SN_900, CodigoNFEProduto, Origem, ModalidadeCalcBC, BCICMS, AliquotaICMS, ValorICMS) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_SN_900") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nPercICms)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & ")"
Else

getDaoNFE.ExecutaSQL "DELETE FROM NFE_PROD_ICMS_SN_900 WHERE CodigoNFEProduto= " & rstDadosProdutos.Fields("CodigoNFEProduto").Value

cSQL = "INSERT INTO NFE_PROD_ICMS_SN_900 " & _
      "(CodigoNFE_PROD_ICMS_SN_900, CodigoNFEProduto, Origem, ModalidadeCalcBC, BCICMS, AliquotaICMS, ValorICMS,modBCST,vBCST,pICMSST,vICMSST) " & _
      "VALUES     (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFE_PROD_ICMS_SN_900") & _
      "," & rstDadosProdutos.Fields("CodigoNFEProduto").Value & _
      "," & rstDadosProdutos.Fields("OrigemDoProduto").Value & _
      "," & rstDadosProdutos.Fields("ModalidadeDetBaseCalc").Value & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nPercICms)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(modBCSt)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorBaseCalc_ST)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nPercImposto_ST)) & _
      "," & TirarVirgulaColocaPonto_Numero(Str(nValorImposto_ST)) & _
       ")"

End If
NFE_ICMS_SN_900 = getDaoNFE.ExecutaSQL(cSQL)

Exit Function
fjdfkjk:
MsgBox Err.Description & " - NFE_ICMS_SN_900"

End Function



'Function NFE_ICMS_Normal_Excluir(nCodigoNFEProduto As double, cSitucaoTrib As String, rstDadosProdutos As ADODB.Recordset) As Boolean
'On Error GoTo fjdfkjk''

'If cSitucaoTrib = "00" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_00(rstDadosProdutos)
'ElseIf cSitucaoTrib = "10" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_10(rstDadosProdutos)
'ElseIf cSitucaoTrib = "20" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_20(rstDadosProdutos)
'ElseIf cSitucaoTrib = "30" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_30(rstDadosProdutos)
'ElseIf cSitucaoTrib = "40" Or cSitucaoTrib = "41" Or cSitucaoTrib = "50" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_40(rstDadosProdutos)
'ElseIf cSitucaoTrib = "51" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_51(rstDadosProdutos)
'ElseIf cSitucaoTrib = "60" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_60(rstDadosProdutos)
'ElseIf cSitucaoTrib = "70" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_70(rstDadosProdutos)
'ElseIf cSitucaoTrib = "90" Then
'    NFE_ICMS_Calcular_Normal = NFE_ICMS_Normal_90(rstDadosProdutos)
'End If

'Exit Function
'fjdfkjk:
'MsgBox Err.Description

'End Function

