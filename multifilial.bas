Attribute VB_Name = "multifilial"



Function CarregaFiliais(nCodigoLoja As Double) As ADODB.Recordset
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
Function CarregaCentroADM(nCodigoLoja As Double) As ADODB.Recordset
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

Function CarregaTabelaPreco(nCodigoLoja As Double) As ADODB.Recordset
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

Function Define_DataCombo_TabelaDePreco(frmAtual As Form, nCodigoLoja As Double)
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

Function MultiFilial_VerSeLojaEFilial2() As Integer
On Error GoTo aksjdaksjdak
Dim nCodigoFilial As Integer
'Dim cStringCNX As String
'Set cnConexao = New ADODB.Connection
Dim rstTmp As New ADODB.Recordset
'cStringCNX = MultiFilial_StringCNX(clDadosCNX("NomeHost"), clDadosCNX("NomeBanco"), clDadosCNX("NomeUsuario"), clDadosCNX("Senha"))

Set dDao_Editor = New DAO_DinnamuS.conexao
dDao_Editor.AbrirConexaoUniversal True
Set rstTmp = dDao_Editor.GerarResultSet("select isnull(DadosDaFilial,'') DadosDaFilial from Sincronismo_DadosFilial")
With rstTmp
     If .RecordCount > 0 Then
        Dim cDados As String
        cDados = .Fields("DadosDaFilial").Value
        If Len(Trim(cDados)) > 0 Then
            Dim clDados As New Collection
            Set clDados = MultiFilial_TratarCodigoFilial(cDados)
            nCodigoFilial = clDados("CodigoLoja")
        Else
            nCodigoFilial = 0
        End If
        
     End If
End With

dDao_Editor.FechaConexaoUniversal , True

MultiFilial_VerSeLojaEFilial2 = nCodigoFilial

Exit Function
aksjdaksjdak:
MsgBox Err.Description

End Function

Function MultiFilial_TratarCodigoFilial(cStringCodificada As String) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim vrDadosFilial  As Variant
Dim vrDadosCampo  As Variant
Dim cString As String
cString = Replace(Replace(cStringCodificada, vbCr, ""), vbLf, "")
'MsgBox "string : " & cString
'MsgBox Base64Decode(cString)

vrDadosFilial = Split(Base64Decode(cString), ";")

vrDadosCampo = Split(vrDadosFilial(0), ":")

nCodigoLoja = CInt(vrDadosCampo(1))
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoLoja"

vrDadosCampo = Split(vrDadosFilial(1), ":")
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoFilial"

Set MultiFilial_TratarCodigoFilial = clRetorno

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function
