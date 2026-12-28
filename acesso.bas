Attribute VB_Name = "AcessoMod"
Public DataDoAcesso As Date
'Public cBancoDinnamus As String
'Public nLojaAtualBancoDinnamus As Integer
Public nCodUsuarioLogado As Double
Public brMetodosDeNegocio As New FUNCOES_EXTRAS.MetodosDeNegocio
Public nUsuarioAutorizador As Double
Public LiberadoDesconto As String


Public Function VerificaAcesso(cNomeModulo As String, Optional nUsuario As Double, Optional bIgnoraLogin As Boolean, Optional cMensagemFormId As String) As Integer
On Error GoTo dkjdfkjdf
     
       If Form1.EoPai = "YNTSAU" Or vTipoUsuario = "Liberado" Then
          VerificaAcesso = 1
          Exit Function
       End If
       Dim lojaAtual As Integer
       lojaAtual = RetornaLojaAtiva()
       If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("CodigoLojaMatriz").Value), 0, Form1.lojaAtual.Recordset.Fields("CodigoLojaMatriz").Value) > 0 Then
          If ConsultarModulo(cNomeModulo) Then
             MsgBox "O módulo solicitado não pode ser acessado nas filiais", vbExclamation
             VerificaAcesso = 0
             Exit Function
          End If
       End If
       If lojaAtual > 0 Then
          'Dim CodigoLojaAtual As Integer
          
          'CodigoLojaAtual = Licenca_LojaAtiva
          
          If ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, lojaAtual) = 0 Or nUsuario < 0 Then
             VerificaAcesso = 0
             If Not bIgnoraLogin Then
                nUsuario = brMetodosDeNegocio.IdentificarUsuarioDinnamuS(cMensagemFormId)
                If nUsuario > 0 Then
                   If ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, lojaAtual) > 0 Then
                      nUsuarioAutorizador = nUsuario
                      VerificaAcesso = 1
                   End If
                End If
             End If

          Else
             VerificaAcesso = 1
          End If
       End If
Exit Function
dkjdfkjdf:
MsgBox Err.Description

End Function

Function ConsultarModulo(cNomeModulo As String) As Integer
On Error GoTo ghghgsfd
          
Form1.Permissoes.RecordSource = "select isnull(acessosomentenamatriz,0) acessosomentenamatriz  from modulosdisponiveis where opcaomenu='" & cNomeModulo & "'"
Form1.Permissoes.Refresh
          
If Form1.Permissoes.Recordset.RecordCount > 0 Then
          
    ConsultarModulo = Form1.Permissoes.Recordset.Fields("acessosomentenamatriz").Value

Else
    ConsultarModulo = False
End If

          
Exit Function
ghghgsfd:
MsgBox Err.Description

End Function
Function ConsultarAcessoDoUsuario(nIdusuario As Integer, cNomeModulo As String, nLoja As Integer) As Integer
On Error GoTo ghghgsfd
          
Form1.Permissoes.RecordSource = "select * from acessousuario where codusuario=" & nIdusuario & " and nomeopcao='" & Trim(cNomeModulo) & "' and acesso='S' and nivel like '" & nLoja & "%'"
Form1.Permissoes.Refresh
          
ConsultarAcessoDoUsuario = Form1.Permissoes.Recordset.RecordCount
          
Exit Function
ghghgsfd:
MsgBox Err.Description

End Function
Function Auditar(cModulo As String, cAcao As String)
On Error GoTo dkjsdksj
'If Form1.CodUsuario = "Text1" Then
'   Exit Function
'End If
Form1.AUDITORIA.Refresh
With Form1.AUDITORIA.Recordset
     .AddNew
     !Codigo = GerarNovoCodigoTabela(Form1.AUDITORIA.ConnectionString, "auditoria")
     !loja = Form1.lojaAtual.Recordset.Fields("CODIGO").Value
     !Usuario = CodUsuario
     !Data = date
     !Hora = Time
     !modulo = cModulo
     !acao = cAcao
     .Update
End With
If cAcao = "ENTROU NO SISTEMA" Then
    'Licenca_AtualizarDataAcesso
End If

Exit Function
dkjsdksj:
MsgBox Err.Description
Resume Next
End Function

Function RetornaCampoDentroDoRecordSet(ByVal cNomeCampo As String, Optional ByVal rDados As ADODB.Recordset, Optional ByVal nTamMaximo As Integer)
On Error GoTo fjkfjdkfjd

cNomeCampoSimples = Mid(cNomeCampo, Rat(cNomeCampo, ".") + 1, Len(cNomeCampo) - Rat(cNomeCampo, ".") - 1)
ccConteudoCampo = ""
For i = 0 To rDados.Fields.Count - 1
    If UCase(rDados.Fields(i).name) = UCase(cNomeCampoSimples) Then
      If rDados.Fields(i).Type = 6 Then
        cConteudoCampo = Format(rDados.Fields(i).Value, "R$ ###,##0.00")
      Else
        cConteudoCampo = rDados.Fields(i).Value & String(IIf(nTamMaximo > 0, nTamMaximo - Len(rDados.Fields(i).Value), 0), " ") & "."
      End If
    End If
Next

RetornaCampoDentroDoRecordSet = cConteudoCampo

Exit Function
fjkfjdkfjd:
MsgBox Err.Description
Resume Next

End Function


Function VerificarAutorizacao(cModulo As String, nIdusuario As Integer) As Boolean

On Error GoTo kdjskjd

If VerificaAcesso(cModulo, CDbl(nIdusuario), True) Then
   VerificarAutorizacao = True
   Exit Function
End If
    
nIdusuario = FormularioIdentificarUsuario()

If VerificaAcesso(cModulo, CDbl(nIdusuario), True) Then
   VerificarAutorizacao = True
   Exit Function
End If


Exit Function
kdjskjd:
MsgBox Err.Description

End Function
Function RetornaNomeVendedor(nCodigo As Double, Optional Cnx As ADODB.Connection) As String
On Error GoTo kfjdkjk

Dim cnConexao As New ADODB.Connection

'Dim dDaoDin As New DAO_DinnamuS.conexao
If Cnx Is Nothing Then
    'cnConexaoUniversal.AbrirConexaoUniversal True
     cnConexao.Open "file name = cnxdinnamus.cnx"
Else
    Set cnConexao = Cnx
End If
RetornaNomeVendedor = CStr(Cnx.Execute("select nome from vendedor where codigo=" & nCodigo)!nome)

If Cnx Is Nothing Then
    Cnx.Close
End If

Exit Function
kfjdkjk:
MsgBox Err.Description

End Function
Function RetornaNomeReVendedor(nCodigo As Double, Optional Cnx As ADODB.Connection) As String
On Error GoTo kfjdkjk

Dim cnConexao As New ADODB.Connection

'Dim dDaoDin As New DAO_DinnamuS.conexao
If Cnx Is Nothing Then
    'cnConexaoUniversal.AbrirConexaoUniversal True
     cnConexao.Open "file name = cnxdinnamus.cnx"
Else
    Set cnConexao = Cnx
End If
RetornaNomeReVendedor = CStr(Cnx.Execute("select nome from revendedor where codigo=" & nCodigo)!nome)

If Cnx Is Nothing Then
    Cnx.Close
End If

Exit Function
kfjdkjk:
MsgBox Err.Description

End Function

Function RetornarDadosFormasDePagamentoRevenda() As Collection
On Error GoTo djskdjsk

Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset

Dim dDaoDin As New DAO_DinnamuS.conexao

dDaoDin.AbrirConexaoUniversal True

Set rstTmp = dDaoDin.GerarResultSet("select chaveunica,codigo,grupoforma,descricao from tiposdepagamentos where destino ='** CONDICIONAL **'")
With rstTmp
     clRetorno.Add .Fields("chaveunica").Value, "chaveunica"
     clRetorno.Add .Fields("codigo").Value, "codigo"
     clRetorno.Add .Fields("grupoforma").Value, "grupoforma"
     clRetorno.Add .Fields("descricao").Value, "descricao"
End With

dDaoDin.FechaConexaoUniversal , True

Set RetornarDadosFormasDePagamentoRevenda = clRetorno

Exit Function
djskdjsk:
MsgBox Err.Description
End Function


Function RetornaNomeUsuario(nCodigo As Integer) As String
On Error GoTo kfjdkjk


Dim dDaoDin As New DAO_DinnamuS.conexao

dDaoDin.AbrirConexaoUniversal True

RetornaNomeUsuario = CStr(dDaoDin.GerarResultSet("select nome from usuario where codigo=" & nCodigo)!nome)

dDaoDin.FechaConexaoUniversal , True

Exit Function
kfjdkjk:
MsgBox Err.Description
End Function


Public Function RetornaLojaAtiva() As Integer
On Error GoTo skdjskj

Dim cLojaAtiva As String
cLojaAtiva = MultiFilial_VerSeLojaEFilial2
 
If cLojaAtiva = "0" Then
   cLojaAtiva = Form1.lojaAtual.Recordset.Fields("codigo").Value
End If

RetornaLojaAtiva = cLojaAtiva

Exit Function
skdjskj:
MsgBox Err.Description
End Function
