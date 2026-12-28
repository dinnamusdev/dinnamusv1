Attribute VB_Name = "submain"
Private dDaoBI As New DAO_DinnamuS.Conexao
Private idUser As New FUNCOES_EXTRAS.MetodosDeNegocio
Public nLoja As Integer
Public nIDUsuarioLogado As Integer
Public Sub Main()
On Error GoTo ErroGeral
     
    If Not BI_AbrirCNX Then End
    
    If Command <> "" Then
        Dim vArr As Variant
        vArr = Split(Command, "|#|", 16)
        If IsNull(vArr(14)) = False Then
            ControleTEF = vArr(0)
            EoPai = vArr(1)
            cCodCaixa = CStr(vArr(2))
            cPorta = vArr(3)
            vECF = vArr(4)
            nLetra = vArr(5)
            CodUsuario = vArr(6)
            nCodUsuarioLogado = vArr(6)
            CodOperadorCaixa = vArr(7)
            vPrimeiraCarga = vArr(8)
            vNomeUsuario = vArr(9)
            vNomeUsuarioCaixa = vArr(10)
            vNomeLoja = vArr(11)
            vCodigoLoja = vArr(12)
            vTipoUsuario = vArr(13)
            'Form1.vFormulario = vArr(14)
            CodVendaCaixa = vArr(15)
            nIDUsuarioLogado = CInt(vCodigoLoja)
        Else
            MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
            End
        End If
    Else
        Dim nCodigoUsuario As Integer
        'nCodigoUsuario = idUser.IdentificarUsuarioDinnamuS("Business Inteligence - DINNAMUS ")
        If nCodigoUsuario > 0 Then
           nLoja = MultiFilial_VerSeLojaEFilial(BI_getDAO)
           'If UsuarioPermissaoDeAcesso(BI_getDAO, nCodigoUsuario, "BIDinnamuS", nLoja) > 0 Then
           '   nIDUsuarioLogado = nCodigoUsuario
           'Else
           '   MsgBox "O usuario não tem acesso ao BI DinnamuS", vbExclamation
           'End If
        Else
        '    MsgBox "Acesso negado ao BI DinnamuS", vbExclamation
        '    End
        End If
    End If

Exit Sub
ErroGeral:
MsgBox "Erro ao executar o módulo de BI:" & Err.Description, vbCritical, "DinnamuS - Automação"
Resume Next
End Sub



Function IniciarCNX() As Boolean
On Error GoTo skdjskj

IniciarCNX = dDaoBI.AbrirConexaoUniversal(True)

Exit Function
skdjskj:
MsgBox Err.Description
End Function

