VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
Begin VB.Form frmMenuEstoq 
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
   Icon            =   "frmMenuEstoq.frx":0000
   LinkTopic       =   "frmControle"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8775
   ScaleWidth      =   4815
   ShowInTaskbar   =   0   'False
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
      Begin DevPowerFlatBttn.FlatBttn fltProdutos 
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
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuEstoq.frx":1CFA
         PictureOver     =   "frmMenuEstoq.frx":20F7
      End
      Begin DevPowerFlatBttn.FlatBttn fltPedidos 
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
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuEstoq.frx":24F4
         PictureOver     =   "frmMenuEstoq.frx":28D4
      End
      Begin DevPowerFlatBttn.FlatBttn fltCompras 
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
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuEstoq.frx":2CB4
         PictureOver     =   "frmMenuEstoq.frx":308A
      End
      Begin DevPowerFlatBttn.FlatBttn fltMovimentacao 
         Height          =   645
         Left            =   1500
         TabIndex        =   4
         Top             =   2055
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
         Picture         =   "frmMenuEstoq.frx":3460
         PictureOver     =   "frmMenuEstoq.frx":39A5
      End
      Begin VB.Image imgCadastro 
         Height          =   5745
         Left            =   150
         Picture         =   "frmMenuEstoq.frx":3EEA
         Top             =   2640
         Width           =   4470
      End
   End
   Begin VB.Menu Cadastro 
      Caption         =   "Módulo de &Estoque"
      Index           =   1
      Begin VB.Menu Produtos 
         Caption         =   "Produtos"
         Index           =   2
         Shortcut        =   ^P
      End
      Begin VB.Menu dv1 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu Grup_SubGrup 
         Caption         =   "&Grupos e Subgrupos"
         Index           =   4
      End
      Begin VB.Menu Grades 
         Caption         =   "G&rades"
         Index           =   5
      End
      Begin VB.Menu Cores 
         Caption         =   "&Cores"
         Index           =   6
      End
      Begin VB.Menu dv2 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu Precos 
         Caption         =   "Tabela de &Preços"
         Index           =   8
         Begin VB.Menu modPreco 
            Caption         =   "&Modificar Preço"
            Index           =   9
         End
         Begin VB.Menu tabPreco 
            Caption         =   "&Criar Tabela de Preço"
            Index           =   10
         End
         Begin VB.Menu reajPreco 
            Caption         =   "Rea&juste de Preço"
            Index           =   11
         End
         Begin VB.Menu mnGeraPLU 
            Caption         =   "Gerar PLU de Balan&ças"
            Index           =   32
         End
      End
      Begin VB.Menu dv3 
         Caption         =   "-"
         Index           =   12
      End
      Begin VB.Menu pedCompra 
         Caption         =   "Pedidos de Compra"
         Index           =   13
         Shortcut        =   ^D
      End
      Begin VB.Menu regCompra 
         Caption         =   "Registrar Compras"
         Index           =   14
         Shortcut        =   ^C
      End
      Begin VB.Menu consPedidaos 
         Caption         =   "Con&sulta Pedidos"
         Index           =   15
      End
      Begin VB.Menu integracaonfe 
         Caption         =   "Integração NFE"
      End
      Begin VB.Menu dv4 
         Caption         =   "-"
         Index           =   16
      End
      Begin VB.Menu movEstoque 
         Caption         =   "Movimentação de Estoque"
         Index           =   17
         Shortcut        =   ^M
      End
      Begin VB.Menu tipMovimentacao 
         Caption         =   "&Tipos de Movimentações"
         Index           =   18
      End
      Begin VB.Menu RepEstoque 
         Caption         =   "Re&posição de Estoque"
         Index           =   30
      End
      Begin VB.Menu Etiquetas 
         Caption         =   "&Etiquetas"
         Index           =   19
      End
      Begin VB.Menu reqmerc 
         Caption         =   "Gerenciar Req."
      End
      Begin VB.Menu dv5 
         Caption         =   "-"
         Index           =   20
      End
      Begin VB.Menu mnInventario 
         Caption         =   "&Inventário"
         Index           =   21
      End
      Begin VB.Menu ColetorDinamus 
         Caption         =   "Coletor DinnamuS"
         Index           =   12
      End
      Begin VB.Menu planilhacoletagem 
         Caption         =   "Planilha de Coletagem"
      End
      Begin VB.Menu exInventario 
         Caption         =   "E&xportar Inventário"
         Index           =   22
      End
      Begin VB.Menu mnLerInventario 
         Caption         =   "&Ler Inventário do Arquivo"
         Index           =   23
      End
      Begin VB.Menu Zerar 
         Caption         =   "&Zerar Estoque"
         Index           =   30
      End
      Begin VB.Menu naocontados 
         Caption         =   "&Produtos Não Contados"
      End
   End
   Begin VB.Menu Prom 
      Caption         =   "&Módulo de Promoção"
      Index           =   24
      Begin VB.Menu defDesc 
         Caption         =   "&Definir Descontos"
         Index           =   25
      End
   End
   Begin VB.Menu Relat 
      Caption         =   "&Relatórios"
      Index           =   26
      Begin VB.Menu retPreco 
         Caption         =   "Relatório de &Preços"
         Index           =   27
      End
      Begin VB.Menu dv6 
         Caption         =   "-"
         Index           =   28
      End
      Begin VB.Menu relMovi 
         Caption         =   "Relatório de &Movimentação"
         Index           =   29
      End
      Begin VB.Menu relPosi 
         Caption         =   "Relatório de Posição de &Estoque"
         Index           =   30
      End
      Begin VB.Menu RelES 
         Caption         =   "Relatório de Entrad&as e Saídas"
         Index           =   32
      End
      Begin VB.Menu resumo_por_produto 
         Caption         =   "Resumo de Transf. Por Produto"
      End
      Begin VB.Menu RelTransf 
         Caption         =   "Relatório de &Transferências de Mercadorias"
         Index           =   33
      End
      Begin VB.Menu multifilial 
         Caption         =   "Multi-Filial"
         Begin VB.Menu estoquefilialsaida 
            Caption         =   "Estoque/Movimentaçao por Filial - Saida"
         End
         Begin VB.Menu estoquefilialentrada 
            Caption         =   "Estoque/Movimentaçao por Filial - Entrada"
         End
         Begin VB.Menu valorquantifilial 
            Caption         =   "Valor/Quantidade em Estoque Por Filial"
         End
      End
      Begin VB.Menu RelProdRotativ 
         Caption         =   "Rotatividade de Produtos"
         Index           =   34
         Visible         =   0   'False
         Begin VB.Menu mnUltimaVenda 
            Caption         =   "Por data da ultima venda"
            Index           =   35
         End
         Begin VB.Menu mnnUltimaTransf 
            Caption         =   "Por data da ultima transferência"
            Index           =   36
         End
         Begin VB.Menu mnnUltimaCompra 
            Caption         =   "Por data da ultima compra"
            Index           =   37
         End
      End
      Begin VB.Menu dv7 
         Caption         =   "-"
         Index           =   31
      End
      Begin VB.Menu mnDemostrat 
         Caption         =   "&Demonstrativo de Vendas Geral"
         Index           =   30
      End
      Begin VB.Menu mnDemostratForn 
         Caption         =   "Demonstratvo de Vendas por &Fornecedor"
         Index           =   31
      End
      Begin VB.Menu rev 
         Caption         =   "Relação de Estoque de Vacinas - REV"
      End
   End
   Begin VB.Menu Sair 
      Caption         =   "&SAIR"
      Index           =   29
   End
End
Attribute VB_Name = "frmMenuEstoq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub AjustaTela()
        frmMenuEstoq.Top = Form1.Height
        frmMenuEstoq.Left = Menu.fmOpcoes.Left
        frmMenuEstoq.Height = Menu.fmOpcoes.Height
        frmMenuEstoq.Width = Form1.Width - Menu.Logo_Fundo.Width
        frMenu.Height = Me.Height - 200
        frMenu.Left = Me.Width - frMenu.Width
        imgCadastro.Top = frMenu.Height - imgCadastro.Height
        imgCadastro.Left = frMenu.Width - imgCadastro.Width
        fltProdutos.Top = frMenu.Height / 30
        fltPedidos.Top = fltProdutos.Top + fltProdutos.Height
        fltCompras.Top = fltPedidos.Top + fltPedidos.Height
        fltMovimentacao.Top = fltCompras.Top + fltCompras.Height

End Sub

Private Sub calculoprecovenda_Click()
Abre_Modulo_Estoque ("FrmCalculoPrecos")
End Sub

Private Sub ColetorDinamus_Click(Index As Integer)
Abre_Modulo_Estoque ("frmMobileGerarSinc")
End Sub

Private Sub estoquefilialentrada_Click()
Abre_Modulo_Estoque ("ESTOQUEPORFILIALENT")
End Sub

Private Sub estoquefilialsaida_Click()
Abre_Modulo_Estoque ("ESTOQUEPORFILIALSAI")
End Sub

Private Sub Form_Activate()
        AjustaTela
End Sub
Private Sub Form_Resize()
        AjustaTela
End Sub

Private Sub fltProdutos_Click()
    Abre_Modulo_Estoque ("CadastroProdutos")
End Sub

Private Sub fltCompras_Click()
    'Form1.FAZ = "S"
    'If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.lojaAtual.Recordset!Codigo, "Venda") = True Then
        Abre_Modulo_Estoque ("Registrar Compra")
    'Else
    '    nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
    'End If
End Sub

Private Sub fltMovimentacao_Click()
    Abre_Modulo_Estoque ("MovProdEst")
End Sub

Private Sub fltPedidos_Click()
    Abre_Modulo_Estoque ("Pedido")
End Sub

Private Sub Cores_Click(Index As Integer)
    Abre_Modulo_Estoque ("CadastrodeCores")
End Sub

Private Sub Grades_Click(Index As Integer)
    Abre_Modulo_Estoque ("cadgrades")
End Sub

Private Sub Grup_SubGrup_Click(Index As Integer)
    Abre_Modulo_Estoque ("cadgrupos")
End Sub

Private Sub integracaonfe_Click()
 Abre_Modulo_Estoque ("frmIntegracaoNFE")
End Sub

Private Sub mnDemostrat_Click(Index As Integer)
    Abre_Modulo_Estoque ("Vemdas_Geral")
End Sub

Private Sub mnDemostratForn_Click(Index As Integer)
    Abre_Modulo_Estoque ("Vemdas_Fornecedor")
End Sub

Private Sub mnGeraPLU_Click(Index As Integer)
    Abre_Modulo_Estoque ("GerarPLU")
End Sub

Private Sub mnInventario_Click(Index As Integer)
    Abre_Modulo_Estoque ("Inventario")
End Sub

Private Sub exInventario_Click(Index As Integer)
    Abre_Modulo_Estoque ("ExportaInventario")
End Sub

Private Sub mnLerInventario_Click(Index As Integer)
    Abre_Modulo_Estoque ("LerInventario")
End Sub

Private Sub mnnUltimaCompra_Click(Index As Integer)
    Abre_Modulo_Estoque ("SEMCOMPRA")
End Sub

Private Sub mnnUltimaTransf_Click(Index As Integer)
    Abre_Modulo_Estoque ("SEMTRANSFERENCIA")
End Sub

Private Sub mnUltimaVenda_Click(Index As Integer)
    Abre_Modulo_Estoque ("SEMMOVIMENTO")
End Sub

Private Sub modPreco_Click(Index As Integer)
    Abre_Modulo_Estoque ("MudarPreco")
End Sub

Private Sub Etiquetas_Click(Index As Integer)
    Abre_Modulo_Estoque ("etiqueta")
End Sub

Private Sub consPedidaos_Click(Index As Integer)
    Abre_Modulo_Estoque ("Consultaregistrar")
End Sub

Private Sub movEstoque_Click(Index As Integer)
    fltMovimentacao_Click
End Sub

Private Sub naocontados_Click()
    Abre_Modulo_Estoque ("frmRelatorioNaoContados")
End Sub

Private Sub pedCompra_Click(Index As Integer)
    fltPedidos_Click
End Sub

Private Sub planilhacoletagem_Click()
    Abre_Modulo_Estoque ("PLANILHA_COLETAGEM")
End Sub

Private Sub Produtos_Click(Index As Integer)
    fltProdutos_Click
End Sub

Private Sub reajPreco_Click(Index As Integer)
    Abre_Modulo_Estoque ("ReajustePreco")
End Sub

Private Sub regCompra_Click(Index As Integer)
    fltCompras_Click
End Sub

Private Sub RelES_Click(Index As Integer)
    Abre_Modulo_Estoque ("ENTRADASAIDA")
End Sub

Private Sub relMovi_Click(Index As Integer)
    Abre_Modulo_Estoque ("MOVIESTOQUE")
End Sub

Private Sub relPosi_Click(Index As Integer)
    Abre_Modulo_Estoque ("POSESTOQUE")
End Sub

Private Sub RelTransf_Click(Index As Integer)
    Abre_Modulo_Estoque ("TRANSFERENCIAS")
End Sub

Private Sub RepEstoque_Click(Index As Integer)
    Abre_Modulo_Estoque ("ReqMercadorias")
End Sub

Private Sub reqmerc_Click()
Abre_Modulo_Estoque ("frmRequisicaoMercadoria")
End Sub

Private Sub resumo_por_produto_Click()
    Abre_Modulo_Estoque ("TRANSF_POR_PRODUTO")
End Sub

Private Sub retPreco_Click(Index As Integer)
    Abre_Modulo_Estoque ("RelTabelaDepreco")
End Sub

Private Sub rev_Click()
    Abre_Modulo_Estoque ("FrmRev")
End Sub

Private Sub Sair_Click(Index As Integer)
    Unload Me
End Sub

Private Sub tabPreco_Click(Index As Integer)
    Abre_Modulo_Estoque ("cadtabpreco")
End Sub

Private Sub tipMovimentacao_Click(Index As Integer)
    Abre_Modulo_Estoque ("TipoMovEstoque")
End Sub

Private Sub defDesc_Click(Index As Integer)
    Abre_Modulo_Estoque ("MudarDesconto")
End Sub

Private Sub valorquantifilial_Click()
    Abre_Modulo_Estoque ("MuiltiFilial_saldoestoque")
End Sub

Private Sub Zerar_Click(Index As Integer)
    Abre_Modulo_Estoque ("zerarestoque")
End Sub
