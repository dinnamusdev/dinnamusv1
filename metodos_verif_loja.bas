Attribute VB_Name = "metodos_verif_loja"
Public Function VerificarLojaAtual() As Integer
On Error GoTo kdjsk

VerificarLojaAtual = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva"))


Exit Function
kdjsk:
MsgBox Err.Description
End Function


Public Function VerificarTipoBio_Usuario(nCodigoLoja As Integer) As Integer
On Error GoTo dgkjkjfk


VerificarTipoBio_Usuario = dDaoDinnamus.GerarResultSet("select isnull(TipoIdentificacaoUsuario,0) TipoIdentificacaoUsuario from lojas where codigo=" & nCodigoLoja)!TipoIdentificacaoUsuario


Exit Function
dgkjkjfk:
MsgBox Err.Description

End Function


Public Function VerificarTipoBio_Vendedor(nCodigoLoja As Integer) As Integer
On Error GoTo dgkjkjfk


VerificarTipoBio_Vendedor = dDaoDinnamus.GerarResultSet("select isnull(TipoIdentificacaoVendedor,0) TipoIdentificacaoVendedor from loja where codigo=" & nCodigoLoja)!TipoIdentificacaoVendedor


Exit Function
dgkjkjfk:
MsgBox Err.Description

End Function


