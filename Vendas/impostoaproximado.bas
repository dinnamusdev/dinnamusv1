Attribute VB_Name = "impostoaproximado"
Public dDaoImposto As New DAO_DinnamuS.conexao
Private Function PesquisarImposto(NCM As String) As Currency
On Error GoTo skjdskjk

Dim PercentualNacional As Currency
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoImposto.GerarResultSet("select aliqnac from DeOlhoNoImposto where codigo='" & NCM & "'")
If rstTmp.RecordCount > 0 Then
   rstTmp.MoveFirst
   
   PercentualNacional = CCur(rstTmp.Fields("aliqnac").Value)
   
   PesquisarImposto = PercentualNacional
End If


Exit Function
skjdskjk:
MsgBox Err.Description
End Function

Public Function Imposto_CalcularImposto(CodigoVenda As Double) As String
On Error GoTo skjdskjk
Dim MsgImpostoAprox As String
Dim ValorImposto As Currency
Dim Liquido As Currency
Dim Percentual As Currency
Dim ValorImpostoItem As Currency
Dim NCM As String
Dim rstTmp As New ADODB.Recordset
Dim totalbruto  As Currency
Dim Desconto As Currency

valortotal = dDaoImposto.GerarResultSet("select isnull(sum(valor),0) total from pagtoorc with (nolock) where codigo=" & CodigoVenda).Fields("total").Value

totalbruto = dDaoImposto.GerarResultSet("select isnull(sum(total),0) total from itensorc with (nolock) where codigo=" & CodigoVenda).Fields("total").Value

If valortotal > 0 Then
    Desconto = Round2(valortotal / totalbruto, 2)
    If Desconto = 1 Then
       Desconto = 0
    End If
    
    Set rstTmp = dDaoImposto.GerarResultSet("select cadproduto.codigonbn ncm,itensorc.liquido,itensorc.total from itensorc with (nolock) inner join itensgradeproduto with (nolock) on itensgradeproduto.chaveunica=itensorc.codprod inner join cadproduto with (nolock) on cadproduto.chaveunica=itensgradeproduto.codigo   where itensorc.codigo=" & CodigoVenda)
    If rstTmp.RecordCount > 0 Then
        While Not rstTmp.EOF
            NCM = IIf(IsNull(rstTmp.Fields("ncm").Value), "", rstTmp.Fields("ncm").Value)
            If Trim(NCM) <> "" Then
               Percentual = PesquisarImposto(NCM)
               If Percentual > 0 Then
                   Liquido = rstTmp.Fields("total").Value - Round2(rstTmp.Fields("total").Value * Desconto, 2)
                   ValorImpostoItem = Round2(Liquido * Round2(Percentual / 100, 2), 2)
                   ValorImposto = ValorImposto + ValorImpostoItem
               End If
            End If
            rstTmp.MoveNext
        Wend
    End If
    
    If ValorImposto > 0 Then
        MsgImpostoAprox = "VAL APROX TRIBUTO R$ " & Format(ValorImposto, "#,##0.00") & " ( " & Round2((ValorImposto / valortotal) * 100, 2) & " %) FONTE:IBPT"
        Imposto_CalcularImposto = MsgImpostoAprox
    End If

End If

Exit Function
skjdskjk:
MsgBox Err.Description
 
End Function

Public Function Imposto_Calcular(CodigoVenda As Double) As Currency
On Error GoTo skjdskjk
Dim MsgImpostoAprox As String
Dim ValorImposto As Currency
Dim Liquido As Currency
Dim Percentual As Currency
Dim ValorImpostoItem As Currency
Dim NCM As String
Dim rstTmp As New ADODB.Recordset
Dim totalbruto  As Currency
Dim Desconto As Currency

valortotal = dDaoImposto.GerarResultSet("select isnull(sum(valor),0) total from pagtoorc with (nolock) where codigo=" & CodigoVenda).Fields("total").Value

totalbruto = dDaoImposto.GerarResultSet("select isnull(sum(total),0) total from itensorc with (nolock) where codigo=" & CodigoVenda).Fields("total").Value

If valortotal > 0 Then
    Desconto = Round2(valortotal / totalbruto, 2)
    If Desconto = 1 Then
       Desconto = 0
    End If
    
    Set rstTmp = dDaoImposto.GerarResultSet("select cadproduto.codigonbn ncm,itensorc.liquido,itensorc.total from itensorc with (nolock) inner join itensgradeproduto with (nolock) on itensgradeproduto.chaveunica=itensorc.codprod inner join cadproduto with (nolock) on cadproduto.chaveunica=itensgradeproduto.codigo   where itensorc.codigo=" & CodigoVenda)
    If rstTmp.RecordCount > 0 Then
        While Not rstTmp.EOF
            NCM = IIf(IsNull(rstTmp.Fields("ncm").Value), "", rstTmp.Fields("ncm").Value)
            If Trim(NCM) <> "" Then
               Percentual = PesquisarImposto(NCM)
               If Percentual > 0 Then
                   Liquido = rstTmp.Fields("total").Value - Round2(rstTmp.Fields("total").Value * Desconto, 2)
                   ValorImpostoItem = Round2(Liquido * Round2(Percentual / 100, 2), 2)
                   ValorImposto = ValorImposto + ValorImpostoItem
               End If
            End If
            rstTmp.MoveNext
        Wend
    End If
    

End If

Imposto_Calcular = ValorImposto

Exit Function
skjdskjk:
MsgBox Err.Description
 
End Function



Public Function Imposto_Calcular_Produto(CodigoVenda As Double, Idunico As Double) As Currency
On Error GoTo skjdskjk
Dim MsgImpostoAprox As String
Dim ValorImposto As Currency
Dim Liquido As Currency
Dim Percentual As Currency
Dim ValorImpostoItem As Currency
Dim NCM As String
Dim rstTmp As New ADODB.Recordset
Dim totalbruto  As Currency
Dim Desconto As Currency

valortotal = dDaoImposto.GerarResultSet("select isnull(sum(valor),0) total from pagtoorc with (nolock) where codigo=" & CodigoVenda).Fields("total").Value

totalbruto = dDaoImposto.GerarResultSet("select isnull(sum(total),0) total from itensorc with (nolock) where codigo=" & CodigoVenda).Fields("total").Value
If valortotal = 0 Then
   valortotal = totalbruto
End If

If valortotal > 0 Then
    'Desconto = Round2(valortotal / totalbruto, 2)
    If Desconto = 1 Then
       Desconto = 0
    End If
    
    Set rstTmp = dDaoImposto.GerarResultSet("select cadproduto.codigonbn ncm,itensorc.liquido,itensorc.total from itensorc with (nolock) inner join itensgradeproduto with (nolock) on itensgradeproduto.chaveunica=itensorc.codprod inner join cadproduto with (nolock) on cadproduto.chaveunica=itensgradeproduto.codigo   where itensorc.codigo=" & CodigoVenda & " and itensorc.idunico=" & Idunico)
    If rstTmp.RecordCount > 0 Then
        While Not rstTmp.EOF
            NCM = IIf(IsNull(rstTmp.Fields("ncm").Value), "", rstTmp.Fields("ncm").Value)
            If Trim(NCM) <> "" Then
               Percentual = PesquisarImposto(NCM)
               If Percentual > 0 Then
                   Liquido = rstTmp.Fields("liquido").Value '- Round2(rstTmp.Fields("total").Value * Desconto, 2)
                   ValorImpostoItem = Round2(Liquido * Round2(Percentual / 100, 2), 2)
                   ValorImposto = ValorImposto + ValorImpostoItem
               End If
            End If
            rstTmp.MoveNext
        Wend
    End If
End If

Imposto_Calcular_Produto = ValorImposto

Exit Function
skjdskjk:
MsgBox Err.Description
 
End Function

