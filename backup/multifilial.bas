Attribute VB_Name = "multifilial"



Function CarregaFiliais(nCodigoLoja As Long) As ADODB.Recordset
On Error GoTo sdksjdsk

If cnConexaoUniversal.Execute("SELECT * FROM SYSOBJECTS WHERE NAME='centroadministrativo'").RecordCount > 0 Then
   Set CarregaFiliais = cnConexaoUniversal.Execute("select CodigoFilial,NomeFilial from Filial where CodigoLoja in (" & RetornarCodigoLojasDaRede(CInt(nCodigoLoja), cnConexaoUniversal.ConnectionString) & ")")
Else
    Set CarregaFiliais = cnConexaoUniversal.Execute("select 1")
End If


Exit Function
sdksjdsk:
MsgBox Err.Description


End Function
Function CarregaCentroADM(nCodigoLoja As Long) As ADODB.Recordset
On Error GoTo sdksjdsk
 
If cnConexaoUniversal.Execute("SELECT * FROM SYSOBJECTS WHERE NAME='centroadministrativo'").RecordCount > 0 Then
  Set CarregaCentroADM = cnConexaoUniversal.Execute("select * from centroadministrativo ")
Else
  Set CarregaCentroADM = cnConexaoUniversal.Execute("select 1 ")
End If


Exit Function
sdksjdsk:
MsgBox Err.Description


End Function

Function CarregaTabelaPreco(nCodigoLoja As Long) As ADODB.Recordset
On Error GoTo sdksjdsk

Set CarregaTabelaPreco = cnConexaoUniversal.Execute("select codigo,descricao from Tabeladepreco where loja=" & nCodigoLoja)


Exit Function
sdksjdsk:
MsgBox Err.Description


End Function

Function Define_DataCombo_Filial(frmAtual As Form, nCodigoLoja As Integer)
On Error GoTo kdskdjsk
 
Dim RST_TMP As New ADODB.Recordset
With frmAtual
    Set RST_TMP = CarregaFiliais(Form1.lojaAtual.Recordset!Codigo)
    
    If RST_TMP.RecordCount = 0 Then
       .dcFilial.Locked = True
       .dcFilial = "<< Local Padrão >>"
    Else
       .dcFilial.Locked = False
       .dcFilial.ListField = "NomeFilial"
       .dcFilial.BoundColumn = "CodigoFilial"
       Set .dcFilial.RowSource = RST_TMP
    End If
End With



 

Exit Function
kdskdjsk:
MsgBox Err.Description
Resume Next
End Function
Function Define_DataCombo_CentroADM(frmAtual As Form, nCodigoLoja As Integer)
On Error GoTo kdskdjsk
 
Dim RST_TMP As New ADODB.Recordset
With frmAtual
    Set RST_TMP = CarregaCentroADM(Form1.lojaAtual.Recordset!Codigo)
    
    If RST_TMP.RecordCount = 0 Then
       .dcCentroAdm.Locked = True
       .dcCentroAdm = "<< Local Padrão >>"
    Else
       .dcCentroAdm.Locked = False
       .dcCentroAdm.ListField = "NomeCentroADM"
       .dcCentroAdm.BoundColumn = "CodigoCentroADM"
       Set .dcCentroAdm.RowSource = RST_TMP
    End If
End With



 

Exit Function
kdskdjsk:
MsgBox Err.Description
Resume Next
End Function

Function Define_DataCombo_TabelaDePreco(frmAtual As Form, nCodigoLoja As Long)
On Error GoTo sdskdjskj

Dim RST_TMP As New ADODB.Recordset
With frmAtual
    Set RST_TMP = CarregaTabelaPreco(nCodigoLoja)
    
    If RST_TMP.RecordCount > 0 Then
       .dcTabelaPreco.Locked = False
       .dcTabelaPreco.ListField = "Descricao"
       .dcTabelaPreco.BoundColumn = "Codigo"
       Set .dcTabelaPreco.RowSource = RST_TMP
    End If
End With


Exit Function
sdskdjskj:
MsgBox Err.Description

End Function


Function VerificaMovimentacaoDeEstoqueParaTransferencia() As Boolean
On Error GoTo fjdkfdjk

If cnConexaoUniversal.Execute("select count(*) TipoMov from tipomovestoque where codigo=15 and tipo='S'")!tipomov > 0 Then
   VerificaMovimentacaoDeEstoqueParaTransferencia = True
End If

If cnConexaoUniversal.Execute("select count(*) TipoMov from tipomovestoque where codigo=16 and tipo='E'")!tipomov > 0 Then
   VerificaMovimentacaoDeEstoqueParaTransferencia = True
End If


Exit Function
fjdkfdjk:
MsgBox Err.Description & "-VerificaMovimentaDeEstoqueParaTransferencia"

End Function


Function ConfirmaTransferencia(teTransEstoque As TransferenciaEstoque, Optional bManterPendente As Boolean) As Boolean
On Error GoTo kjdkjkkjds
Dim cStringSQL As String

cStringSQL = "UPDATE DADOSTRANSF SET DATA='" & Format(teTransEstoque.Data, "mm/dd/yy hh:MM:ss") & "',FEITO='" & IIf(bManterPendente, "N", "S") & "',LOJA=" & teTransEstoque.LOJAORIGEM & _
            ",tabelapreco='" & teTransEstoque.TABELAPRECO & "',tipotransf=" & teTransEstoque.TipoTrans & ",RESPOSAVEL='" & teTransEstoque.Responsavel & "',MOTORISTA='" & _
            teTransEstoque.Motorista & "',CARRO='" & teTransEstoque.Carro & "',LOJADESTINO=" & teTransEstoque.LojaDestino & ",SITUACAO=2" & _
            IIf(teTransEstoque.LocalEstoqueOrigem <> 0, ", LocalEstoqueDestino=" & teTransEstoque.LocalEstoqueOrigem, "") & _
             " WHERE CODIGO=" & teTransEstoque.Codigo
 

cnConexaoUniversal.Execute cStringSQL

ConfirmaTransferencia = True

Exit Function
kjdkjkkjds:
MsgBox Err.Description & "- ConfirmaTransferencia " & cStringSQL
End Function


