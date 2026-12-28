Attribute VB_Name = "Variaveis_Globais"

Public clArquivosSelecionadosMod As New Collection
Public cCodCaixa As String
Public nLojaAtualShell As Integer
Public PrimeiraCarga As Integer
Public cPorta As String
Public vECF As String
Public vMensagemAbertura As String
Public nLetra As Integer
Public CodUsuario As String
Public CodOperadorCaixa As String
Public vPrimeiraCarga As String
Public vNomeUsuario As String
Public vNomeUsuarioCaixa As String
Public vNomeLoja As String
Public vCodigoLoja As Integer
Public vTipoUsuario As String
Public vVendedorAcesso As Integer
Public mensagem_usuario As String
Public vImpressoraPadrao As String
Public vCaixaAcesso As Integer
Public cEoPai As String
Public vFormulario As String
Private dDaoCnx As New DAO_DinnamuS.conexao

Public Function getDao() As DAO_DinnamuS.conexao
On Error GoTo kdjskjdk

If dDaoCnx.GetObjetoConexao.State <> 1 Then
   dDaoCnx.AbrirConexaoUniversal True
End If

Set getDao = dDaoCnx

Exit Function
kdjskjdk:
MsgBox Err.Description

End Function
Function lojaAtual(rstDadosLojas As ADODB.Recordset) As ADODB.Recordset
On Error GoTo kdjskjdk

If IsNull(rstDadosLojas!codigolojamatriz) Then
   Set lojaAtual = rstDadosLojas
Else
   Set lojaAtual = getDao().GerarResultSet("select * from lojas where codigo=" & rstDadosLojas!codigolojamatriz)
End If

Exit Function
kdjskjdk:
MsgBox Err.Description
End Function
