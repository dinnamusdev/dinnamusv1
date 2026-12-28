VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
Begin VB.Form frmMenuCad 
   Appearance      =   0  'Flat
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   8775
   ClientLeft      =   7200
   ClientTop       =   2190
   ClientWidth     =   4815
   ControlBox      =   0   'False
   FillColor       =   &H0045C0EF&
   FillStyle       =   0  'Solid
   Icon            =   "frmMenuCad.frx":0000
   LinkTopic       =   "frmControle"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8775
   ScaleWidth      =   4815
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame frMenu 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   4815
      Begin DevPowerFlatBttn.FlatBttn fltClientes 
         Height          =   645
         Left            =   1500
         TabIndex        =   1
         Top             =   480
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   1138
         BorderStyle     =   0
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuCad.frx":1CFA
         PictureOver     =   "frmMenuCad.frx":20A9
      End
      Begin DevPowerFlatBttn.FlatBttn fltUsuario 
         Height          =   645
         Left            =   1500
         TabIndex        =   2
         Top             =   1125
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   1138
         BorderStyle     =   0
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuCad.frx":2458
         PictureOver     =   "frmMenuCad.frx":2855
      End
      Begin DevPowerFlatBttn.FlatBttn fltVendedores 
         Height          =   645
         Left            =   1500
         TabIndex        =   3
         Top             =   1770
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   1138
         BorderStyle     =   0
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuCad.frx":2C52
         PictureOver     =   "frmMenuCad.frx":309A
      End
      Begin VB.Image imgCadastro 
         Height          =   5745
         Left            =   270
         Picture         =   "frmMenuCad.frx":34E2
         Stretch         =   -1  'True
         Top             =   2760
         Width           =   4470
      End
   End
   Begin VB.Menu Cadastro 
      Caption         =   "Módulo de &Cadastro"
      Index           =   1
      Begin VB.Menu Clientes 
         Caption         =   "Clientes"
         Index           =   2
         Shortcut        =   ^L
      End
      Begin VB.Menu dv1 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu mnFornecedores 
         Caption         =   "&Fornecedores"
         Index           =   4
      End
      Begin VB.Menu transp 
         Caption         =   "&Transportadoras"
      End
      Begin VB.Menu mnFabricantes 
         Caption         =   "Fa&bricantes"
         Index           =   5
      End
      Begin VB.Menu dv2 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu admCartoes 
         Caption         =   "&Administradores de Cartões"
         Index           =   7
      End
      Begin VB.Menu bancos 
         Caption         =   "&Bancos, Agências e Contas Correntes"
         Index           =   8
      End
      Begin VB.Menu dv3 
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu Usuarios 
         Caption         =   "Usuários"
         Index           =   10
         Shortcut        =   ^U
      End
      Begin VB.Menu Acesso 
         Caption         =   "Acesso &Usuário"
         Index           =   11
      End
      Begin VB.Menu Caixas 
         Caption         =   "Cadastro de Cai&xas"
         Index           =   12
      End
      Begin VB.Menu setap1 
         Caption         =   "-"
      End
      Begin VB.Menu Vendedores 
         Caption         =   "Vendedores"
         Index           =   13
         Shortcut        =   ^E
      End
      Begin VB.Menu perfilcomissao 
         Caption         =   "Perfil de Comissionamento"
         Visible         =   0   'False
      End
      Begin VB.Menu revendedor 
         Caption         =   "Revendedor"
         Visible         =   0   'False
      End
      Begin VB.Menu dv4 
         Caption         =   "-"
         Index           =   14
      End
      Begin VB.Menu ClassFiscal 
         Caption         =   "&Classificação Fiscal"
         Index           =   15
         Visible         =   0   'False
      End
      Begin VB.Menu Operacoes 
         Caption         =   "&Natureza de Operações"
         Index           =   17
      End
      Begin VB.Menu dv5 
         Caption         =   "-"
         Index           =   18
      End
      Begin VB.Menu PlanosContas 
         Caption         =   "&Plano de Contas"
         Index           =   19
      End
      Begin VB.Menu Pagamentos 
         Caption         =   "F&ormas de Pagamentos"
         Index           =   20
      End
      Begin VB.Menu dv6 
         Caption         =   "-"
         Index           =   21
      End
      Begin VB.Menu funcionario 
         Caption         =   "Funcionários"
         Visible         =   0   'False
      End
      Begin VB.Menu Feriados 
         Caption         =   "Feria&dos"
         Index           =   22
         Visible         =   0   'False
      End
      Begin VB.Menu mnProfissoes 
         Caption         =   "P&rofissões"
         Index           =   23
         Visible         =   0   'False
      End
      Begin VB.Menu interfaceFinanceiro 
         Caption         =   "Interface Financeira"
         Visible         =   0   'False
         Begin VB.Menu Identificadores 
            Caption         =   "Identificadores de Campo"
         End
         Begin VB.Menu PadraoContabil 
            Caption         =   "Padrão Contábill"
         End
      End
   End
   Begin VB.Menu Sair 
      Caption         =   "&SAIR"
      Index           =   24
   End
End
Attribute VB_Name = "frmMenuCad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub AjustaTela()
On Error GoTo Erro

        frmMenuCad.Top = Form1.Height
        frmMenuCad.Left = Menu.fmOpcoes.Left
        frmMenuCad.Height = Menu.fmOpcoes.Height
        frmMenuCad.Width = Form1.Width - Menu.Logo_Fundo.Width
        frMenu.Height = Me.Height - 200
        frMenu.Left = Me.Width - frMenu.Width
        imgCadastro.Top = frMenu.Height - imgCadastro.Height
        imgCadastro.Left = frMenu.Width - imgCadastro.Width
        fltClientes.Top = frMenu.Height / 30
        fltUsuario.Top = fltClientes.Top + fltClientes.Height
        fltVendedores.Top = fltUsuario.Top + fltUsuario.Height
        If fltVendedores.Top + fltVendedores.Height > imgCadastro.Top Then
            imgCadastro.Height = imgCadastro.Height - ((fltVendedores.Top + fltVendedores.Height) - imgCadastro.Top)
            imgCadastro.Width = imgCadastro.Width - ((fltVendedores.Top + fltVendedores.Height) - imgCadastro.Top)
            imgCadastro.Top = frMenu.Height - imgCadastro.Height - 150
            imgCadastro.Left = frMenu.Width - imgCadastro.Width
        End If

Exit Sub
Erro:
MsgBox "Erro ao redimencionar tela." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Feriados_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("TabFeriado")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
        AjustaTela
        fltClientes.Enabled = True
        fltUsuario.Enabled = True
        fltVendedores.Enabled = True
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub
Private Sub Form_Resize()
        AjustaTela
End Sub

Private Sub fltClientes_Click()
On Error GoTo Erro
    fltClientes.Enabled = False
    Abre_Modulo_Cadastro ("cadclientes")
    fltClientes.Enabled = True
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub fltUsuario_Click()
On Error GoTo Erro
    fltUsuario.Enabled = False
    Abre_Modulo_Cadastro ("frmusuario")
    fltUsuario.Enabled = True
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub fltVendedores_Click()
On Error GoTo Erro
    fltVendedores.Enabled = False
    Abre_Modulo_Cadastro ("frmvendedor")
    fltVendedores.Enabled = True
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub admCartoes_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("Adminstradoras")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Clientes_Click(Index As Integer)
On Error GoTo Erro
    fltClientes_Click
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub bancos_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("cadbancos")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub funcionario_Click()
Abre_Modulo_Cadastro ("frmFuncionarios_Listagem")
End Sub

Private Sub Identificadores_Click()
Abre_Modulo_Cadastro ("frmIdentificador")
End Sub

Private Sub mnFornecedores_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("fornecedores")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Acesso_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("ControleDeAcesso")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Caixas_Click(Index As Integer)
On Error GoTo Erro
    If frmMenuVendas.LocalizaJanelasAbertas = False Then
        Abre_Modulo_Cadastro ("CadCaixa")
    Else
        MsgBox "É necessário fechar todas as telas de do módulo vendas.", vbInformation, "Automação DinnamuS"
    End If
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub PadraoContabil_Click()
Abre_Modulo_Cadastro ("frmPadraoContabil")

End Sub

Private Sub perfilcomissao_Click()
Abre_Modulo_Cadastro ("PerfilComissao")
End Sub

Private Sub revendedor_Click()
Abre_Modulo_Cadastro ("frmRevendedor")
End Sub

Private Sub Sair_Click(Index As Integer)
    Unload Me
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub transp_Click()
Abre_Modulo_Cadastro ("Transportadoras")
End Sub

Private Sub Usuarios_Click(Index As Integer)
On Error GoTo Erro
    fltUsuario_Click
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Vendedores_Click(Index As Integer)
On Error GoTo Erro
    fltVendedores_Click
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Operacoes_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("NaturezaOperacaoes")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub AliquotasICMS_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("aliquotas")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub ClassFiscal_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("ClassificacaoFiscal")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub PlanosContas_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("PlanoDeContas")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Pagamentos_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("TiposdePagamentos")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub mnProfissoes_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("Profissoes")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub mnFabricantes_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Cadastro ("fabricantes")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

