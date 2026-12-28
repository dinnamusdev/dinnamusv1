Attribute VB_Name = "Module2"
Public nCodUsuarioLogado As Integer
Public brMetodosDeNegocio As New FUNCOES_EXTRAS.MetodosDeNegocio
Public nUsuarioAutorizador As Integer
Public LiberadoDesconto As String
Public Function VerificaAcesso(cNomeModulo As String, Optional nUsuario As Integer, Optional bIgnoraLogin As Boolean, Optional cMensagemFormId As String) As Integer
On Error GoTo dkjdfkjdf
     
       If Form1.EoPai = "YNTSAU" Or vTipoUsuario = "Liberado" Then
          VerificaAcesso = 1
          Exit Function
       End If
       
       If Form1.lojaAtual.Recordset.RecordCount > 0 Then
          If ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, Form1.lojaAtual.Recordset!Codigo) = 0 Then
             VerificaAcesso = 0
             If Not bIgnoraLogin Then
                nUsuario = brMetodosDeNegocio.IdentificarUsuarioDinnamuS(cMensagemFormId)
                If nUsuario > 0 Then
                   If ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, Form1.lojaAtual.Recordset!Codigo) > 0 Then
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

Public Function Repli2(ByVal cLetra As String, ByVal nVezes As Integer) As String
        cRetorno = ""
        For i = 1 To nVezes
            cRetorno = cRetorno & cLetra
        Next
        Repli2 = cRetorno
End Function


Function Auditar(cModulo As String, cAcao As String)
On Error GoTo dkjsdksj
If CodUsuario = "Text1" Then
   Exit Function
End If
Form1.AUDITORIA.Refresh
With Form1.AUDITORIA.Recordset
     .AddNew
     !Usuario = CodUsuario
     !Data = Date
     !Hora = Time
     !modulo = cModulo
     !acao = cAcao
     .Update
End With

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
    If UCase(rDados.Fields(i).Name) = UCase(cNomeCampoSimples) Then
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

'pega posição de argumento, a partir da direita
Public Function Rat2(ByVal vgAlvo As String, ByVal Pesq As String) As Integer
 Dim i As Integer, RetVal As Integer, _
     j As Integer, p As String                    'dimensiona
 RetVal = False                                   'prepara retorno falso
 j = Len(Pesq$)                                   'pega tamanho da string a pesquisar
 For i = Len(vgAlvo$) To 1 Step -1                'corre de trás para a frente
  p$ = Mid$(vgAlvo$, i, j)                        'para comparar...
  If p$ = Pesq$ Then                              'se achou,
   RetVal = i                                     'prepara para retornar posição
   Exit For                                       'sai do for...
  End If
 Next
 Rat2 = RetVal                                     'retorna posição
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

Function VerificarAutorizacao(cModulo As String, nIdusuario As Integer) As Boolean

On Error GoTo kdjskjd

If VerificaAcesso(cModulo, nIdusuario, True) Then
   VerificarAutorizacao = True
   Exit Function
End If
    
nIdusuario = FormularioIdentificarUsuario()

If VerificaAcesso(cModulo, nIdusuario, True) Then
   VerificarAutorizacao = True
   Exit Function
End If


Exit Function
kdjskjd:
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

