Attribute VB_Name = "gerenciarpdv"
Public DaoGerPDV As New DAO_DinnamuS.conexao

Public Function GerenciaPDV_ListarPDV() As ADODB.Recordset
On Error GoTo jjdskjdsk
Dim RstPDV As New ADODB.Recordset

Set RstPDV = DaoGerPDV.GerarResultSet("SELECT distinct (case when isnull(sp.hostname,'')='' then 'off-line'else 'ON-LINE' END)  statuspdv, cfg.ativo, CFG.CodigoPDV, CFG.Host, CFG.CaixaVinculadoAoPDV, R.Data AS UltimoSincCadastro, (CASE WHEN r.data = NULL THEN NULL ELSE DATEDIFF(day, " & _
                      "r.data, getdate()) END) AS DiasDoUltimoSincCad, E.DataEnvio AS UltimoEnvioMovimento, (CASE WHEN r.data = NULL THEN NULL ELSE DATEDIFF(day, " & _
                      " E.DataEnvio, getdate()) END) AS DiasDoUlimoSincMov, " & _
                      " c.nome NomeCaixa, u.nome NomeOperador, " & _
                      " case when c.status ='A' THEN 'ABERTO' ELSE 'FECHADO' END STATUS , cfg.caixavinculadoaopdv caixapdv " & _
"FROM         off_ConfiguracaoEstacao CFG LEFT OUTER JOIN " & _
                      "off_HistoricoSincronismoEnvio E ON CFG.CodigoPDV = E.CodigoPDV LEFT OUTER JOIN " & _
                      "off_HistoricoSincronismo R ON CFG.CodigoPDV = R.CodigoPDV " & _
                      "inner join caixas c on Cfg.CaixaVinculadoAoPDV=c.codigo " & _
                      "inner join usuario u on c.operadorcx=u.codigo " & _
                      "left outer join  master..sysprocesses  sp on sp.hostname= (CAST(cfg.host AS varchar(100)) COLLATE Latin1_General_Ci_Ai) " & _
                      "and sp.program_name='jTDS'")

Set GerenciaPDV_ListarPDV = RstPDV

Exit Function
jjdskjdsk:
MsgBox Err.Description
End Function


Public Function GerenciaPDV_ListarNotificacoes(Situacao As String) As ADODB.Recordset
On Error GoTo jjdskjdsk
Dim RstNotif As New ADODB.Recordset

Set RstNotif = DaoGerPDV.GerarResultSet("SELECT * FROM OFF_NOTIFICACAO WHERE " & IIf(Situacao = "NAO LIDAS", "", "NOT") & " id in (select distinct idnotificacao from off_notificacao_det where isnull(ok,0)=0)  order by data desc")



Set GerenciaPDV_ListarNotificacoes = RstNotif

Exit Function
jjdskjdsk:
MsgBox Err.Description
End Function


Public Function GerenciaPDV_ListarNotificacoesDetalhes(IDNotificacao As Double) As ADODB.Recordset
On Error GoTo jjdskjdsk
Dim RstNotif As New ADODB.Recordset

Set RstNotif = DaoGerPDV.GerarResultSet("SELECT DISTINCT idnotificacao, CODIGOPRODUTO,NOMEPRODUTO FROM OFF_NOTIFICACAO_DET WHERE IDNOTIFICACAO=" & IDNotificacao)


Set GerenciaPDV_ListarNotificacoesDetalhes = RstNotif

Exit Function
jjdskjdsk:
MsgBox Err.Description
End Function


Public Function GerenciaPDV_ListarNotificacoesDetalhes_Info(CodigoProduto As Double, IDNotificacao As Double) As ADODB.Recordset
On Error GoTo jjdskjdsk
Dim RstNotif As New ADODB.Recordset

Set RstNotif = DaoGerPDV.Gerar_ResultSet_Editaval("SELECT  * FROM OFF_NOTIFICACAO_DET WHERE IDNOTIFICACAO=" & IDNotificacao & " and  codigoproduto= " & CodigoProduto, adOpenStatic, adLockOptimistic)

GerenciarPDV_Atualizar_SituacaoPendencias RstNotif

Set GerenciaPDV_ListarNotificacoesDetalhes_Info = RstNotif

Exit Function
jjdskjdsk:
MsgBox Err.Description
End Function

Function GerenciarPDV_AtualizarNotificacao(CodigoNotificacao As Double) As Boolean
On Error GoTo sdkskdjk

DaoGerPDV.IniciarTransaction

If DaoGerPDV.ExecutaSQL("update OFF_NOTIFICACAO_det set ok=1 where idnotificacao=" & CodigoNotificacao) Then
    DaoGerPDV.GravarTransacao
    GerenciarPDV_AtualizarNotificacao = True
Else
    DaoGerPDV.DefazerTransacao
End If



Exit Function
sdkskdjk:
MsgBox Err.Description
End Function
Function GerenciarPDV_ExcluirNotificacao(CodigoNotificacao As Double) As Boolean
On Error GoTo sdkskdjk

DaoGerPDV.IniciarTransaction

If DaoGerPDV.ExecutaSQL("delete OFF_NOTIFICACAO  where id=" & CodigoNotificacao) Then
    DaoGerPDV.GravarTransacao
    GerenciarPDV_ExcluirNotificacao = True
Else
    DaoGerPDV.DefazerTransacao
End If



Exit Function
sdkskdjk:
MsgBox Err.Description
End Function
Function GerenciarPDV_NotificacaoOK(IDNotificacao As Double) As Boolean
On Error GoTo fjdfkdjk

If DaoGerPDV.GerarResultSet("select count(*) from off_notificacao_det where isnull(ok,0)=0").RecordCount = 0 Then
    GerenciarPDV_NotificacaoOK = True
End If
Exit Function
fjdfkdjk:
MsgBox Err.Description
End Function
Function GerenciarPDV_Atualizar_SituacaoPendencias(rstTmp_Det As ADODB.Recordset) As Boolean
On Error GoTo skjskjd

'Dim rstTmp_Det As New ADODB.Recordset
Dim rstTmp_Prod As New ADODB.Recordset
Dim CodigoProduto As Double
Dim Campo As String

CodigoProduto = rstTmp_Det.Fields("codigoproduto").Value

Set rstTmp_Prod = DaoGerPDV.GerarResultSet("select isnull(codigonbn,'') codigonbn ,isnull(tributaçãoicms,'') tributaçãoicms ,isnull(codaliquota,'') codaliquota,isnull(percentualdeicms,0) percentualdeicms from cadproduto where codigo=" & CodigoProduto)

With rstTmp_Det
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              Campo = rstTmp_Det.Fields("campo").Value
              If Campo = "codigonbn" Then
                 If Len(rstTmp_Prod.Fields(Campo).Value) = 8 Then
                    rstTmp_Det.Fields("ok") = True
                 End If
              ElseIf Campo = "tributaçãoicms" Then
                  If Len(Trim(rstTmp_Prod.Fields(Campo).Value)) > 0 Then
                    rstTmp_Det.Fields("ok") = True
                  End If
              ElseIf Campo = "codaliquota" Then
                 If Len(rstTmp_Prod.Fields(Campo).Value) > 0 Then
                     rstTmp_Det.Fields("ok") = True
                 End If
              ElseIf Campo = "percentualdeicms" Then
                 If rstTmp_Prod.Fields(Campo).Value > 0 Then
                     rstTmp_Det.Fields("ok") = True
                 End If
              End If
                
              rstTmp_Det.UpdateBatch adAffectAllChapters
        
              .MoveNext
        Wend
     End If
     
End With

GerenciarPDV_Atualizar_SituacaoPendencias = True
Exit Function
skjskjd:
MsgBox Err.Description
End Function





