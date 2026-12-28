Attribute VB_Name = "Module1"


Public Sub Abre_Modulo_Estoque(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
     
    If DataDoAcesso <> date Then
       If Not Licenca_ValidarInstalacao Then
          End
       End If
    End If
   'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
   ' InputBox "", "", vStr
        vStr = CurDir & "\DinEstoque.exe "
        ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
    'End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Cadastro(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
    'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
    'InputBox "", "", vStr
     'If Licenca_ValidarInstalacao Then
         If DataDoAcesso <> date Then
       If Not Licenca_ValidarInstalacao Then
          End
       End If
    End If

        vStr = CurDir & "\DinCadastro.exe "
        ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
    'End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Financeiro(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
    'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
    'InputBox "", "", vStr
    If DataDoAcesso <> date Then
       If Not Licenca_ValidarInstalacao Then
          End
       End If
    End If
     
     
     'If Licenca_ValidarInstalacao Then
        vStr = CurDir & "\DinFinanceiro.exe "
        ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
    'End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub
Public Sub Abre_Modulo_Venda_Antiga(vFormulario As String)
On Error GoTo sdskj

    Dim ValRet
    Dim vStr As String
     'If Licenca_ValidarInstalacao Then
    If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.lojaAtual.Recordset!Codigo, vFormulario) Then
        vStr = CurDir & "\DinVendas.exe "
        'Debug.Print vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
        ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
    Else
        nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
    End If
    'End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub
Public Sub Abre_Modulo_bi(vFormulario As String)
On Error GoTo sdskj

    Dim ValRet
    Dim vStr As String
    'If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.LojaAtual.Recordset!Codigo, vFormulario) Then
        vStr = CurDir & "\BI_DINNAMUS.exe "
        'Debug.Print vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
        ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
    'Else
   '     nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
   ' End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Venda(vFormulario As String)
On Error GoTo sdskj
    If DataDoAcesso <> date Then
       If Not Licenca_ValidarInstalacao Then
          End
       End If
    End If
     
     
     'If Licenca_ValidarInstalacao Then
    Dim ValRet
    Dim vStr As String
    If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.lojaAtual.Recordset!Codigo, vFormulario) Then
        vStr = CurDir & "\DinVendas.exe "
        'Debug.Print vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
        ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
    Else
        nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
    End If
    'End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Checkout(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
    'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
    'InputBox "", "", vStr
    vStr = CurDir & "\DinCheckOut.exe "
    ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Configuracoes(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
   'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
   ' InputBox "", "", vStr
    'If Licenca_ValidarInstalacao Then
    vStr = CurDir & "\DinOutros.exe "
    ValRet = Shell(vStr & ControleTEF & "|#|" & cEoPai & "|#|" & cCodCaixa & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & nLojaAtualShell & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
    'End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

