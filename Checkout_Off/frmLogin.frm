VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form off_frmLogin 
   BorderStyle     =   0  'None
   ClientHeight    =   3285
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5115
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   3285
   ScaleWidth      =   5115
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Identificação do Usuário"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1965
      Left            =   30
      TabIndex        =   6
      Top             =   1275
      Width           =   5040
      Begin VB.CheckBox chkFicarEmModoOff 
         Caption         =   "Ficar em Modo OFF-LINE"
         Height          =   225
         Left            =   105
         TabIndex        =   11
         Top             =   1680
         Width           =   2265
      End
      Begin MSDataListLib.DataCombo dcLojas 
         Height          =   315
         Left            =   2070
         TabIndex        =   1
         Top             =   510
         Width           =   2865
         _ExtentX        =   5054
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.TextBox txtLojas 
         Height          =   300
         Left            =   1035
         TabIndex        =   0
         Top             =   510
         Width           =   1005
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3555
         TabIndex        =   5
         Top             =   1350
         Width           =   1350
      End
      Begin VB.CommandButton cmdLogin 
         Caption         =   "&Entrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2055
         TabIndex        =   4
         Top             =   1350
         Width           =   1485
      End
      Begin VB.TextBox txtSenha 
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1035
         PasswordChar    =   "#"
         TabIndex        =   3
         Top             =   1350
         Width           =   1005
      End
      Begin VB.TextBox txtUsuario 
         Height          =   300
         Left            =   1035
         TabIndex        =   2
         Top             =   930
         Width           =   1005
      End
      Begin VB.Label Label3 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Lojas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   90
         TabIndex        =   10
         Top             =   510
         Width           =   960
      End
      Begin VB.Label txtNomeUsuario 
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2055
         TabIndex        =   9
         Top             =   930
         Width           =   2850
      End
      Begin VB.Label Label2 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Senha"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   90
         TabIndex        =   8
         Top             =   1350
         Width           =   960
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Usuário"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   90
         TabIndex        =   7
         Top             =   930
         Width           =   960
      End
   End
   Begin VB.Image Image3 
      Height          =   1245
      Left            =   0
      Picture         =   "frmLogin.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   5115
   End
End
Attribute VB_Name = "off_frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub chkFicarEmModoOff_Click()
AtualizarModoPadraoTrabalho chkFicarEmModoOff.Value
End Sub

Private Sub cmdFechar_Click()
Unload Me
End
End Sub
Function AtualizarModoPadraoTrabalho(nModo As Integer) As Boolean
On Error GoTo sdjsk

Dim cModo As String

SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Modo_Checkout", CStr(nModo)


Exit Function
sdjsk:
MsgBox Err.Description
End Function


Function InicializarUI() As Boolean
On Error GoTo sdkjskj

If Not Inicializar_dcLojas() Then Exit Function

If Not Inicializar_LojaAtual() Then
   MsgBox "Nao foi definido uma loja atual", vbExclamation
   Exit Function
End If

txtUsuario.SetFocus

InicializarUI = True


Exit Function
sdkjskj:
MsgBox Err.Description
End Function
Function Inicializar_LojaAtual() As Boolean
On Error GoTo dkjskjdk

Dim cLoja As String

cLoja = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva")
If Len(Trim(cLoja)) > 0 Then
   txtLojas = cLoja
   dcLojas.BoundText = txtLojas
   Inicializar_LojaAtual = True
End If



Exit Function
dkjskjdk:
MsgBox Err.Description
End Function

Function Inicializar_dcLojas() As Boolean
On Error GoTo sdkjskj

'Set dcLojas.RowSource = Checkout_Off_GerarResultSet("select codigo,nome from lojas")
dcLojas.ListField = "Nome"
dcLojas.BoundColumn = "Codigo"



Inicializar_dcLojas = True
Exit Function
sdkjskj:
MsgBox Err.Description
End Function
Sub LimparCamposEFocar()
txtNomeUsuario = ""
txtUsuario = ""
txtSenha = ""
txtUsuario.SetFocus
End Sub
Private Sub cmdLogin_Click()
On Error GoTo dkjskjd

If Len(Trim(txtUsuario)) > 0 And Len(Trim(txtSenha)) > 0 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = Checkout_LocalizarUsuario(txtLojas, txtUsuario, txtSenha)
   With rstTmp
        If .RecordCount > 0 Then
           If Not IIf(IsNull(.Fields("caixa").Value), False, .Fields("caixa").Value) And Not IIf(IsNull(.Fields("acesso_caixa").Value), False, .Fields("acesso_caixa").Value) Then
              MsgBox "O operador não possue acesso ao caixa", vbExclamation
              LimparCamposEFocar
           Else
                Dim rstDadosCaixa As New ADODB.Recordset
                
                Checkout_SetarVariaveisGlobais rstTmp, txtLojas
                
                If IIf(IsNull(.Fields("caixa").Value), False, .Fields("caixa").Value) Then
                   'Usuario é Operador de Caixa
                   Set rstDadosCaixa = Checkout_CarregarDadosCaixa(txtLojas, , .Fields("Codigo").Value)
                Else
                   'Usuário é um gerente
                   Set rstDadosCaixa = Checkout_CarregarDadosCaixa(txtLojas)
                End If
                If rstDadosCaixa.RecordCount = 0 Then
                   If IIf(IsNull(.Fields("caixa").Value), False, .Fields("caixa").Value) Then
                        'trampo para o operador de caixa - Abrir Caixa
                        If MsgBox("O operador [ " & txtNomeUsuario & " ] não possue nenhum caixa aberto" & vbCrLf & vbCrLf & "Deseja abrir o caixa?", vbInformation + vbYesNo, "CAIXA FECHADO") = vbYes Then
                            'CodUsuario = rstTMp.Fields("Codigo").Value
                            cCodCaixa = ""
                            off_frmAbrirCaixa.nCodigoLoja = txtLojas
                            off_frmAbrirCaixa.Show 1
                            If Len(Trim(cCodCaixa)) = 0 Then
                               MsgBox "Não foi aberto nenhum caixa", vbExclamation
                               LimparCamposEFocar
                               Exit Sub
                            Else
                                Set rstDadosCaixa = Checkout_CarregarDadosCaixa(CInt(txtLojas), CInt(cCodCaixa))
                            End If
                        Else
                            LimparCamposEFocar
                            Exit Sub
                        End If
                   Else
                       MsgBox "Você não tem o perfil de operador de caixa", vbExclamation
                       LimparCamposEFocar
                       Exit Sub
                   End If
                 Else
                    'Gerente
                    If IIf(IsNull(.Fields("Acesso_Caixa").Value), False, .Fields("Acesso_Caixa").Value) Then
                       Dim nCodigoCaixaSelecionado As Integer
                       frmListarCaixasAberto.nCodigoLoja = txtLojas
                       frmListarCaixasAberto.Show 1
                       nCodigoCaixaSelecionado = frmListarCaixasAberto.nCaixaSelecionado
                       If nCodigoCaixaSelecionado > 0 Then
                          Set rstDadosCaixas = Checkout_CarregarDadosCaixa(txtLojas, nCodigoCaixaSelecionado)
                       Else
                           MsgBox "Nenhum caixa foi selecionado!", vbExclamation
                           LimparCamposEFocar
                           Exit Sub
                       End If
                    End If
                    ' carregar dados do operador de caixa
                    Set rstTmp = Checkout_LocalizarUsuario(txtLojas, , , rstDadosCaixa!OperadorCX)
                    
                    If IsNull(rstTmp!codvenda) Then
                        MsgBox "Não existe um vendedor vinculado ao caixa", vbExclamation
                        LimparCamposEFocar
                        Exit Sub
                    End If
                  
                End If
                
                off_CheckOut.nCodigoCaixa = rstDadosCaixa.Fields("codigo").Value
                off_CheckOut.lblCaixa = rstDadosCaixa.Fields("Nome").Value
                off_CheckOut.dcVendedor.BoundText = rstTmp.Fields("Codvenda").Value
                off_CheckOut.Operador = rstTmp!nome
                off_CheckOut.empresa1 = dcLojas
                off_CheckOut.nLoja = CInt(txtLojas)
                Unload Me
                off_CheckOut.Show
           End If
        Else
            MsgBox "Usuário e/ou Senha não localizados", vbExclamation, "Login"
            LimparCamposEFocar
        End If
   End With
End If


Exit Sub
dkjskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcLojas_LostFocus()
txtLojas = dcLojas.BoundText
End Sub

Private Sub Form_Activate()
On Error GoTo skjskdj

If Not InicializarUI() Then
    MsgBox "Não foi possível inicializar UI", vbExclamation
    Unload Me
End If

If CheckOut_Off_ModoTrabalho Then
   chkFicarEmModoOff.Enabled = True
   If GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG\", "Modo_Checkout") = "1" Then
      
      chkFicarEmModoOff.Value = 1
   Else
      
      chkFicarEmModoOff.Value = 0
   End If
Else
   chkFicarEmModoOff.Enabled = False
End If

    
Exit Sub
skjskdj:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
        cmdFechar_Click
End If
End Sub

Private Sub txtLojas_LostFocus()
dcLojas.BoundText = txtLojas
End Sub

Private Sub txtUsuario_LostFocus()
On Error GoTo skjsjkd

If Len(Trim(txtUsuario)) > 0 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = Checkout_LocalizarUsuario(txtLojas, txtUsuario)
   With rstTmp
        If .RecordCount > 0 Then
           txtNomeUsuario = IIf(IsNull(!nome), "", !nome)
        Else
           MsgBox "Usuário não localizado", vbExclamation, "Login"
           txtUsuario = ""
           txtUsuario.SetFocus
        End If
   End With
End If


Exit Sub
skjsjkd:
MsgBox Err.Description
End Sub

Function Checkout_SetarVariaveisGlobais(rstData1 As ADODB.Recordset, nCodigoLoja As Integer) As Boolean
On Error GoTo Erro

Dim cUsuario As String
Dim nCodigoAcesso  As String
Dim nRet As Integer
Dim vNomeECF As String
Dim vPortaECF As String
Dim UsuarioVisaoTotal As Boolean
Dim UsuarioGerente As Boolean
Dim UsuarioAcessaCaixa As Boolean
'Menu.bJaExibiuAgenda = False
vGerenteCaixa = 0
vOperadorCaixaGerente = ""
vCodCaixaGerente = 0
vCodVendGerent = 0
                    
nCodigoAcesso = rstData1!codigo
vNomeUsuario = rstData1!nome
vNomeUsuarioCaixa = cUsuario
CodUsuario = nCodigoAcesso
CodOperadorCaixa = nCodigoAcesso


UsuarioCaixa = IIf(IsNull(rstData1!caixa), False, rstData1!caixa) Or IIf(IsNull(rstData1!gerente), False, rstData1!gerente)
UsuarioAcessaCaixa = IIf(IsNull(rstData1!Acesso_Caixa), 0, rstData1!Acesso_Caixa)
UsuarioVisaoTotal = IIf(IsNull(rstData1!Acesso_Sistema), 0, rstData1!Acesso_Sistema)
UsuarioGerente = IIf(IsNull(rstData1!gerente), 0, rstData1!gerente)
CodUsuarioCaixaVenda = IIf(IsNull(rstData1!codvenda), 0, rstData1!codvenda)

If UsuarioCaixa = True And UsuarioVisaoTotal = False And UsuarioGerente = False Then
    vTipoUsuario = "Caixa"
    checkout_Carrega_Informacoes_ECF CInt(nCodigoAcesso), nCodigoLoja
ElseIf UsuarioVisaoTotal Then
    
    If UsuarioVisaoTotal Then
       vTipoUsuario = "Liberado"
       'ListaCaixasAbertos cUsuario, nCodigoAcesso
    Else
       vTipoUsuario = "Caixa_Liberado"
    End If
    
    checkout_Carrega_Informacoes_ECF CInt(nCodigoAcesso), nCodigoLoja
    
ElseIf UsuarioGerente = True Then
    vTipoUsuario = "Gerente"
    'frmEscolhaCaixa.Show 1

    If vGerenteCaixa = 1 Then
        If nTipoBioDinnamuS = 1 Then
           vInicio = True
           'Form_Activate
        Else
            
            Exit Function
        End If
    ElseIf vGerenteCaixa = 2 Then
        If vCodCaixaGerente <> 0 Then
            CodUsuarioCaixaVenda = vCodVendGerent
            UsuarioCaixa = True
            cCodCaixa = vCodCaixaGerente
            checkout_Carrega_Informacoes_ECF CInt(vOperadorCaixaGerente), nCodigoLoja
            vNomeUsuario = cUsuario
            cCodCaixa = vCodCaixaGerente
            CodUsuario = nCodigoAcesso
            CodOperadorCaixa = vOperadorCaixaGerente
            vNomeUsuarioCaixa = vNomeUsuarioCaixa
            vCodigoLoja = nCodigoLoja
            nRet = Checkout_Auditar("DINNAMUS", "ENTROU NO SISTEMA")
            Checkout_SetarVariaveisGlobais = True
            Exit Function
        End If
    End If
ElseIf UsuarioAcessaCaixa = True Then
    vTipoUsuario = "Usuario_Caixa"
    'ListaCaixasAbertos cUsuario, nCodigoAcesso
ElseIf UsuarioVisaoTotal = True Then
    vTipoUsuario = "Liberado"
    'ListaCaixasAbertos cUsuario, nCodigoAcesso
Else
    vTipoUsuario = "vendedor"
End If
              
Checkout_SetarVariaveisGlobais = True
    
Exit Function
Erro:
MsgBox Err.Description


End Function


