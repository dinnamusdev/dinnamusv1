Attribute VB_Name = "Module7"
Public dDaoNotaFiscalCidada As New DAO_DinnamuS.conexao
Public NotaFiscalCidadao_DOC As String
Public NotaFiscalCidadao_Nome As String
Function NotaFiscalCidada_Registrar(cDoc As String, CNOME As String, nLoja As Integer, cIDECF As String, COO As String, dData As Date, nValor As Currency, cCodigoNotaSistema As String) As Boolean
On Error GoTo sdkjskdj

If dDaoNotaFiscalCidada.IniciarTransaction Then
   
   If NotaFiscalCidada_Registrar_Acao(cDoc, CNOME, nLoja, cIDECF, COO, dData, nValor, cCodigoNotaSistema) Then
       dDaoNotaFiscalCidada.GravarTransacao
   Else
       dDaoNotaFiscalCidada.DefazerTransacao
   End If
   
End If

NotaFiscalCidada_Registrar = True

Exit Function
sdkjskdj:
MsgBox Err.Description
End Function
Function NotaFiscalCidada_Registrar_Acao(cDoc As String, CNOME As String, nLoja As Integer, cIDECF As String, COO As String, dData As Date, nValor As Currency, cCodigoNotaSistema As String) As Boolean
On Error GoTo sdkjskdj

If Not NotaFiscalCidada_GravaContribuinte(cDoc, CNOME) Then Exit Function

If Not NotaFiscalCidada_GravaNota(cDoc, nLoja, cIDECF, COO, dData, nValor, cCodigoNotaSistema) Then Exit Function

NotaFiscalCidada_Registrar_Acao = True

Exit Function
sdkjskdj:
MsgBox Err.Description
End Function

Function NotaFiscalCidada_GravaContribuinte(cDoc As String, CNOME As String) As Boolean
On Error GoTo kdfjfkk


If dDaoNotaFiscalCidada.GerarResultSet("select 1 from nfc_consumidor where idconsumidor='" & cDoc & "'").RecordCount = 0 Then
    NotaFiscalCidada_GravaContribuinte = dDaoNotaFiscalCidada.ExecutaSQL("insert into NFC_Consumidor(idconsumidor,Nome) values('" & cDoc & "','" & CNOME & "')")
Else
    NotaFiscalCidada_GravaContribuinte = True
End If


Exit Function
kdfjfkk:
MsgBox Err.Description
End Function

Function NotaFiscalCidada_GravaNota(IDConsumidor As String, nLoja As Integer, cIDECF As String, COO As String, dData As Date, nValor As Currency, cCodigoNotaSistema As String) As Boolean
On Error GoTo kdfjfkk


NotaFiscalCidada_GravaNota = dDaoNotaFiscalCidada.ExecutaSQL("insert into NFC_Nota(id,loja,idecf,coo,data,valor,idconsumidor,codigonotasistema) values(" & GerarNovoCodigoTabela(dDaoNotaFiscalCidada.GetObjetoConexao, "NFC_Nota") & "," & nLoja & ",'" & cIDECF & "','" & COO & "','" & Format(dData, "mm/dd/yy") & "'," & FormatarNumeroQuery(nValor) & ",'" & IDConsumidor & "','" & cCodigoNotaSistema & "')")


Exit Function
kdfjfkk:
MsgBox Err.Description
End Function


Function NotaFiscalCidada_PesquisarContribuinte(cDoc As String) As ADODB.Recordset
On Error GoTo kfjskdjk

Set NotaFiscalCidada_PesquisarContribuinte = dDaoNotaFiscalCidada.GerarResultSet("select * from nfc_CONSUMIDOR where idconsumidor='" & cDoc & "'")


Exit Function
kfjskdjk:
MsgBox Err.Description
End Function
