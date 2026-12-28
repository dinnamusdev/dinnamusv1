Attribute VB_Name = "ResumeCotacao"
Public Const cQueryPadrao = "do.Codigo,do.CodigoCotacao, do.data,do.Vendedor,do.TotalBruto"
Public Function ResumoCotacoes_ResumoGeral(bConsultaGeral As Boolean, Optional dDataInicial As Date, Optional dDataFinal As Date, Optional nLoja As Integer) As Collection
On Error GoTo skdjsk

Dim clRetorno As New Collection
Dim rstDadosPrimeiraUltimaNota As ADODB.Recordset

clRetorno.Add ResumoCotacoes_ResumoGeral_Primeira_Ultima_Nota(bConsultaGeral, dDataInicial, dDataFinal, nLoja), "PrimeiraUltimaNota"

clRetorno.Add ResumoCotacoes_ResumoGeral_CotacoesEmAberto(bConsultaGeral, dDataInicial, dDataFinal, nLoja), "CotacoesEmAberto"

clRetorno.Add ResumoCotacoes_ResumoGeral_CotacoesPendentes(bConsultaGeral, dDataInicial, dDataFinal, nLoja), "CotacoesPendentes"

clRetorno.Add ResumoCotacoes_ResumoGeral_CotacoesCanceladas(bConsultaGeral, dDataInicial, dDataFinal, nLoja), "CotacoesCanceladas"

clRetorno.Add ResumoCotacoes_ResumoGeral_NotasEfetivadas(bConsultaGeral, dDataInicial, dDataFinal, nLoja), "NotasEfetivadas"

clRetorno.Add ResumoCotacoes_ResumoGeral_NotasCanceladas(bConsultaGeral, dDataInicial, dDataFinal, nLoja), "NotasCanceladas"

Set ResumoCotacoes_ResumoGeral = clRetorno

Exit Function
skdjsk:
MsgBox Err.Description

End Function


Private Function ResumoCotacoes_ResumoGeral_Primeira_Ultima_Nota(bConsultaGeral As Boolean, dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As Collection
On Error GoTo skdjskj


Dim cString As String
Dim rstTmp As New ADODB.Recordset
Dim nPrimeiroCodigo As Double, nUltimaCodigo As Double

cString = "select PrimeiraNotaCotacao=isnull(min(codigocotacao),0), UltimaNotaCotacao=isnull(max(codigocotacao),0) " & _
        "From dadosorc where loja= " & nLoja & " and isnull(feito,'')='S'" & _
        IIf(Not bConsultaGeral, " and Data>='" & Format(dDataInicial, "mm/dd/yy") & "' and Data<='" & Format(dDataFinal, "mm/dd/yy") & "'", "")

Set rstTmp = cnConexaoUniversal.Execute(cString)
nPrimeiroCodigo = rstTmp!PrimeiraNotaCotacao
nUltimaCodigo = rstTmp!UltimaNotaCotacao

cString = "select PrimeiraNotaCotacao=isnull(min(sequencia),0), UltimaNotaCotacao=isnull(max(sequencia),0) " & _
        "From dados_cancelamento where cast(codigocotacao as varchar) like '" & nLoja & "0%' and " & _
        IIf(Not bConsultaGeral, " Data>='" & Format(dDataInicial, "mm/dd/yy") & "' and Data<='" & Format(dDataFinal, "mm/dd/yy") & "'", "")

Set rstTmp = cnConexaoUniversal.Execute(cString)

If rstTmp.RecordCount > 0 Then
    If nPrimeiroCodigo = 0 Then
       nPrimeiroCodigo = rstTmp!PrimeiraNotaCotacao
    Else
        If rstTmp!PrimeiraNotaCotacao < nPrimeiroCodigo And rstTmp!PrimeiraNotaCotacao > 0 Then
           nPrimeiroCodigo = rstTmp!PrimeiraNotaCotacao
        End If
    End If
    
    
    If rstTmp!UltimaNotaCotacao > nUltimaCodigo Then
       nUltimaCodigo = rstTmp!UltimaNotaCotacao
    End If
    
    Set ResumoCotacoes_ResumoGeral_Primeira_Ultima_Nota = New Collection
    
    With ResumoCotacoes_ResumoGeral_Primeira_Ultima_Nota
        .Add nPrimeiroCodigo, "PrimeiraNota"
        .Add nUltimaCodigo, "UltimaNota"
    End With
End If

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function



Private Function ResumoCotacoes_ResumoGeral_CotacoesEmAberto(bConsultaGeral As Boolean, dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskj

Dim cStringSQL As String

cStringSQL = "select " & cQueryPadrao & " from Dadosorc do  Where loja=" & nLoja & " and  isnull(Feito,'')='N' and isnull(do.recebido,'') <>'S' and isnull(do.recebido,'')<>'R'  and isnull(do.recebido,'')<>'G' " & IIf(Not bConsultaGeral, " and do.data>='" & Format(dDataInicial, "mm/dd/yy") & "' and do.data<='" & Format(dDataFinal, "mm/dd/yy") & "'", "") & " order by do.Codigo"

Set ResumoCotacoes_ResumoGeral_CotacoesEmAberto = cnConexaoUniversal.Execute(cStringSQL)


Exit Function
skdjskj:
MsgBox Err.Description

End Function


Private Function ResumoCotacoes_ResumoGeral_CotacoesPendentes(bConsultaGeral As Boolean, dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskj

Dim cStringSQL As String

cStringSQL = "select " & cQueryPadrao & " from Dadosorc do  Where  loja=" & nLoja & " and isnull(do.Feito,'')='S' and isnull(do.recebido,'') <>'S' and isnull(do.recebido,'')<>'R'  and isnull(do.recebido,'')<>'G' " & IIf(Not bConsultaGeral, " and do.data>='" & Format(dDataInicial, "mm/dd/yy") & "' and do.data<='" & Format(dDataFinal, "mm/dd/yy") & "'", "") & " order by do.Codigo"

Set ResumoCotacoes_ResumoGeral_CotacoesPendentes = cnConexaoUniversal.Execute(cStringSQL)


Exit Function
skdjskj:
MsgBox Err.Description

End Function


Private Function ResumoCotacoes_ResumoGeral_CotacoesCanceladas(bConsultaGeral As Boolean, dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskj

Dim cStringSQL As String

cStringSQL = "select dc.CodigoCotacao Codigo, dc.Sequencia CodigoCotacao ,dc.data,v.Nome Vendedor,dc.Valor TotalBruto from dados_cancelamento dc left outer join  Vendedor v on v.codigo=dc.Vendedor and v.loja=" & nLoja & " where cast(codigocotacao as varchar) like '" & nLoja & "0%'  and  dc.TipoCancelamento in (2,3)  " & IIf(Not bConsultaGeral, " and dc.data>='" & Format(dDataInicial, "mm/dd/yy") & "' and dc.data<='" & Format(dDataFinal, "mm/dd/yy") & "'", "") & " order by dc.CodigoCotacao"

Set ResumoCotacoes_ResumoGeral_CotacoesCanceladas = cnConexaoUniversal.Execute(cStringSQL)



Exit Function
skdjskj:
MsgBox Err.Description

End Function


Private Function ResumoCotacoes_ResumoGeral_NotasEfetivadas(bConsultaGeral As Boolean, dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskj

Dim cStringSQL As String

cStringSQL = "select " & cQueryPadrao & " from Dadosorc do  Where loja=" & nLoja & " and isnull(do.recebido,'') ='S' " & IIf(Not bConsultaGeral, " and do.data>='" & Format(dDataInicial, "mm/dd/yy") & "' and data<='" & Format(dDataFinal, "mm/dd/yy") & "'", "") & " order by do.Codigo"

Set ResumoCotacoes_ResumoGeral_NotasEfetivadas = cnConexaoUniversal.Execute(cStringSQL)


Exit Function
skdjskj:
MsgBox Err.Description

End Function


Private Function ResumoCotacoes_ResumoGeral_NotasCanceladas(bConsultaGeral As Boolean, dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskj

Dim cStringSQL As String

cStringSQL = "select dc.CodigoCotacao Codigo , dc.Sequencia CodigoCotacao ,dc.data,v.nome Vendedor,dc.Valor TotalBruto from dados_cancelamento dc left outer join  Vendedor v on v.codigo=dc.Vendedor and v.loja=" & nLoja & " where cast(codigocotacao as varchar) like '" & nLoja & "0%'  and  dc.TipoCancelamento =0  " & IIf(Not bConsultaGeral, " and dc.data>='" & Format(dDataInicial, "mm/dd/yy") & "' and dc.data<='" & Format(dDataFinal, "mm/dd/yy") & "'", "") & " order by dc.CodigoCotacao"

Set ResumoCotacoes_ResumoGeral_NotasCanceladas = cnConexaoUniversal.Execute(cStringSQL)




Exit Function
skdjskj:
MsgBox Err.Description

End Function

