VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form frmMenuOutros 
   Appearance      =   0  'Flat
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   8775
   ClientLeft      =   7200
   ClientTop       =   2490
   ClientWidth     =   4815
   ControlBox      =   0   'False
   FillColor       =   &H0045C0EF&
   FillStyle       =   0  'Solid
   Icon            =   "frmMenuOutros.frx":0000
   LinkTopic       =   "frmControle"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8775
   ScaleWidth      =   4815
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame frMenu 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Caption         =   "-"
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   4815
      Begin DevPowerFlatBttn.FlatBttn fltLoja 
         Height          =   645
         Left            =   1500
         TabIndex        =   1
         Top             =   120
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "frmMenuOutros.frx":1CFA
         PictureOver     =   "frmMenuOutros.frx":2011
      End
      Begin DevPowerFlatBttn.FlatBttn fltEnvia 
         Height          =   645
         Left            =   1500
         TabIndex        =   2
         Top             =   765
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "frmMenuOutros.frx":2328
         PictureOver     =   "frmMenuOutros.frx":2777
      End
      Begin DevPowerFlatBttn.FlatBttn fltRecebe 
         Height          =   645
         Left            =   1500
         TabIndex        =   3
         Top             =   1410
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "frmMenuOutros.frx":2BC6
         PictureOver     =   "frmMenuOutros.frx":305A
      End
      Begin VB.Image imgCadastro 
         Height          =   5880
         Left            =   240
         Picture         =   "frmMenuOutros.frx":34EE
         Stretch         =   -1  'True
         Top             =   2640
         Width           =   4500
      End
   End
   Begin VB.Menu Contiguracoes 
      Caption         =   "Módulo de &Configurações"
      Index           =   1
      Begin VB.Menu Loja 
         Caption         =   "Loja de Operação"
         Index           =   2
         Shortcut        =   ^L
      End
      Begin VB.Menu cnfBasica 
         Caption         =   "Configurações &Básicas"
         Index           =   30
      End
      Begin VB.Menu dv1 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu Grup_SubGrup 
         Caption         =   "Configuração do &Carnê"
         Index           =   4
      End
      Begin VB.Menu desativar 
         Caption         =   "Desativar Instalação"
         Index           =   1212
      End
   End
   Begin VB.Menu Matriz 
      Caption         =   "&Matriz/Filial"
      Index           =   13
      Begin VB.Menu EnviaVendas 
         Caption         =   "&Envia Movimentação de Vendas Para Matriz"
         Index           =   14
      End
      Begin VB.Menu RecebeVendas 
         Caption         =   "&Recebe Movimentação de vendas da Filial"
         Index           =   15
      End
      Begin VB.Menu dv2 
         Caption         =   "-"
         Index           =   16
      End
      Begin VB.Menu RecebeEstoque 
         Caption         =   "Receber Estoque do Depósito"
         Index           =   17
         Shortcut        =   ^R
      End
      Begin VB.Menu EnviaEstoque 
         Caption         =   "Enviar Estoque Para Filial"
         Index           =   18
         Shortcut        =   ^E
      End
   End
   Begin VB.Menu Cons 
      Caption         =   "C&onsignação"
      Index           =   5
      Begin VB.Menu remCossig 
         Caption         =   "Remessa de Consignação"
         Index           =   6
      End
      Begin VB.Menu recConsig 
         Caption         =   "Recebimento de Consignação"
         Index           =   7
      End
   End
   Begin VB.Menu Conv 
      Caption         =   "Con&vênio"
      Index           =   8
      Begin VB.Menu cadConven 
         Caption         =   "&Cadastro de Convênios"
         Index           =   9
      End
      Begin VB.Menu cadAssoci 
         Caption         =   "Cadastro de &Associados"
         Index           =   10
      End
      Begin VB.Menu Compras 
         Caption         =   "Com&pras"
         Index           =   11
      End
      Begin VB.Menu relMensal 
         Caption         =   "Relatório &Mensal"
         Index           =   12
      End
   End
   Begin VB.Menu mnFerramentas 
      Caption         =   "&Ferramentas"
      Index           =   19
      Begin VB.Menu copiProd 
         Caption         =   "&Copiar Produtos Entre Lojas"
         Index           =   20
      End
      Begin VB.Menu recArq 
         Caption         =   "&Receber Arquivos"
         Index           =   21
      End
      Begin VB.Menu sincProd 
         Caption         =   "&Sincronizar Produtos"
         Index           =   22
      End
      Begin VB.Menu dv3 
         Caption         =   "-"
         Index           =   23
      End
      Begin VB.Menu CorrigiCod 
         Caption         =   "Corri&gir Código"
         Index           =   24
      End
      Begin VB.Menu ajChaves 
         Caption         =   "A&juste das Chaves Lógicas"
         Index           =   25
      End
      Begin VB.Menu mnAjusteNovoCaixa 
         Caption         =   "Ajuste do Novo Caixa"
         Index           =   29
      End
      Begin VB.Menu mnGeraCodPLU 
         Caption         =   "Gerar códigos para &PLU"
         Index           =   30
      End
      Begin VB.Menu mnAjusteNovoCadastro 
         Caption         =   "Ajuste do Novo Cadastro de Produtos"
         Index           =   31
      End
      Begin VB.Menu Convert 
         Caption         =   "Con&verções"
         Index           =   26
         Begin VB.Menu convShop 
            Caption         =   "Conversão de dados Shop 7"
            Index           =   27
         End
      End
   End
   Begin VB.Menu Sair 
      Caption         =   "&SAIR"
      Index           =   28
   End
End
Attribute VB_Name = "frmMenuOutros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub AjustaTela()
        frmMenuOutros.Top = Form1.Height
        frmMenuOutros.Left = Menu.fmOpcoes.Left
        frmMenuOutros.Height = Menu.fmOpcoes.Height
        frmMenuOutros.Width = Form1.Width - Menu.Logo_Fundo.Width
        frMenu.Height = Me.Height - 200
        frMenu.Left = Me.Width - frMenu.Width
        imgCadastro.Top = frMenu.Height - imgCadastro.Height - 150
        imgCadastro.Left = frMenu.Width - imgCadastro.Width
        fltLoja.Top = frMenu.Height / 30
        fltRecebe.Top = fltLoja.Top + fltLoja.Height
        fltEnvia.Top = fltRecebe.Top + fltRecebe.Height
        If fltEnvia.Top + fltEnvia.Height > imgCadastro.Top Then
            imgCadastro.Height = imgCadastro.Height - ((fltEnvia.Top + fltEnvia.Height) - imgCadastro.Top)
            imgCadastro.Width = imgCadastro.Width - ((fltEnvia.Top + fltEnvia.Height) - imgCadastro.Top)
            imgCadastro.Top = frMenu.Height - imgCadastro.Height - 150
            imgCadastro.Left = frMenu.Width - imgCadastro.Width
        End If

End Sub


Private Sub cadAssoci_Click(Index As Integer)
CadAssociados.Show 1
End Sub

Private Sub cadConven_Click(Index As Integer)
CadConvenio.Show 1
End Sub

Private Sub cnfBasica_Click(Index As Integer)
SeleImpressora.Show 1
End Sub

Private Sub Compras_Click(Index As Integer)
VendaConvenio.Show 1
End Sub

Private Sub desativar_Click(Index As Integer)
Desativacao.Show 1
End Sub

Private Sub EnviaEstoque_Click(Index As Integer)
fltEnvia_Click
End Sub

Private Sub EnviaVendas_Click(Index As Integer)
TransfVenda.Show 1
End Sub

Private Sub fltEnvia_Click()
Transferencia.Show 1
End Sub

Private Sub fltLoja_Click()
cadlojas.Show 1
End Sub

Private Sub fltRecebe_Click()
ReceberEstoque.Show 1
End Sub

Private Sub Form_Activate()
        AjustaTela
       If Form1.EoPai <> "YNTSAU" Then
           frmMenuOutros.mnFerramentas(19).Visible = False
       End If
End Sub
Private Sub Form_Resize()
        AjustaTela
End Sub

Private Sub Loja_Click(Index As Integer)
fltLoja_Click
End Sub

Private Sub mnAjusteNovoCadastro_Click(Index As Integer)
AjusteNovoCadastroProduto.Show 1
End Sub

Private Sub mnAjusteNovoCaixa_Click(Index As Integer)
AjusteNovoCaixa.Show 1
End Sub

Private Sub mnGeraCodPLU_Click(Index As Integer)
GeraCodigoPLU.Show 1
End Sub

Private Sub recArq_Click(Index As Integer)
ReceberArquivos.Show 1
End Sub

Private Sub RecebeEstoque_Click(Index As Integer)
fltRecebe_Click
End Sub

Private Sub RecebeVendas_Click(Index As Integer)
RecVendas.Show 1
End Sub

Private Sub relMensal_Click(Index As Integer)
relconvenio.Show 1
End Sub

Private Sub remCossig_Click(Index As Integer)
Consignacao.tipodocumento = "Consignação"
Consignacao.Show 1
End Sub

Private Sub Sair_Click(Index As Integer)
Unload Me
End Sub

Private Sub sincProd_Click(Index As Integer)
Sincronismo.Show 1
End Sub

Private Sub copiProd_Click(Index As Integer)
CopiarProdutos.Show 1
End Sub

Private Sub ajChaves_Click(Index As Integer)
AjusteChaves.Show 1
End Sub

Private Sub convShop_Click(Index As Integer)
shop7.Show 1
End Sub

Private Sub CorrigiCod_Click(Index As Integer)
Form5.Show 1
End Sub

