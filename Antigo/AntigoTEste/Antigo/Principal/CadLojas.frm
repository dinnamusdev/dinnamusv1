VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form cadlojas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Lojas - Contas"
   ClientHeight    =   7605
   ClientLeft      =   4680
   ClientTop       =   2100
   ClientWidth     =   8790
   Icon            =   "CadLojas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7605
   ScaleWidth      =   8790
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab tabPrincipal 
      Height          =   4575
      Left            =   120
      TabIndex        =   12
      Top             =   1920
      Width           =   8565
      _ExtentX        =   15108
      _ExtentY        =   8070
      _Version        =   393216
      Style           =   1
      Tab             =   2
      TabHeight       =   520
      TabCaption(0)   =   "Cadastro"
      TabPicture(0)   =   "CadLojas.frx":1CFA
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "lblLabels(10)"
      Tab(0).Control(1)=   "lblLabels(9)"
      Tab(0).Control(2)=   "lblLabels(8)"
      Tab(0).Control(3)=   "lblLabels(5)"
      Tab(0).Control(4)=   "lblLabels(7)"
      Tab(0).Control(5)=   "lblLabels(6)"
      Tab(0).Control(6)=   "lblLabels(4)"
      Tab(0).Control(7)=   "lblLabels(3)"
      Tab(0).Control(8)=   "lblLabels(2)"
      Tab(0).Control(9)=   "lblLabels(1)"
      Tab(0).Control(10)=   "lblLabels(0)"
      Tab(0).Control(11)=   "MaskEdBox1"
      Tab(0).Control(12)=   "txtFields(9)"
      Tab(0).Control(13)=   "txtFields(8)"
      Tab(0).Control(14)=   "txtFields(7)"
      Tab(0).Control(15)=   "txtFields(6)"
      Tab(0).Control(16)=   "txtFields(5)"
      Tab(0).Control(17)=   "txtFields(4)"
      Tab(0).Control(18)=   "txtFields(3)"
      Tab(0).Control(19)=   "txtFields(2)"
      Tab(0).Control(20)=   "txtFields(1)"
      Tab(0).Control(21)=   "txtFields(0)"
      Tab(0).ControlCount=   22
      TabCaption(1)   =   "Configurações"
      TabPicture(1)   =   "CadLojas.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblLabels(19)"
      Tab(1).Control(1)=   "lblLabels(16)"
      Tab(1).Control(2)=   "lblLabels(15)"
      Tab(1).Control(3)=   "lblLabels(13)"
      Tab(1).Control(4)=   "lblLabels(12)"
      Tab(1).Control(5)=   "lblLabels(11)"
      Tab(1).Control(6)=   "Frame3"
      Tab(1).Control(7)=   "MaskEdBox4"
      Tab(1).Control(8)=   "MaskEdBox3"
      Tab(1).Control(9)=   "MaskEdBox2"
      Tab(1).Control(10)=   "txtFields(13)"
      Tab(1).Control(11)=   "txtFields(11)"
      Tab(1).Control(12)=   "txtFields(10)"
      Tab(1).Control(13)=   "Frame2"
      Tab(1).ControlCount=   14
      TabCaption(2)   =   "Métodos de Trabalho"
      TabPicture(2)   =   "CadLojas.frx":1D32
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "SSTab1"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      Begin VB.Frame Frame2 
         Caption         =   "Impressões"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   -74920
         TabIndex        =   45
         Top             =   2400
         Width           =   8320
         Begin VB.ComboBox Combo5 
            DataField       =   "PadraoImpressao"
            DataSource      =   "dtgrupo"
            Height          =   315
            ItemData        =   "CadLojas.frx":1D4E
            Left            =   3840
            List            =   "CadLojas.frx":1D58
            TabIndex        =   20
            Text            =   "Bobina (Mini-Impressora)"
            Top             =   1320
            Width           =   2895
         End
         Begin VB.TextBox txtFields 
            DataField       =   "mensagem"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   12
            Left            =   1365
            MaxLength       =   100
            TabIndex        =   18
            Top             =   420
            Width           =   6795
         End
         Begin VB.ComboBox Combo3 
            DataField       =   "campoimpressonota"
            DataSource      =   "dtgrupo"
            Height          =   315
            ItemData        =   "CadLojas.frx":1D80
            Left            =   3840
            List            =   "CadLojas.frx":1D90
            TabIndex        =   19
            Text            =   "Combo3"
            Top             =   840
            Width           =   2880
         End
         Begin VB.Label lblLabels 
            Caption         =   "Padrão de Impressão nas telas de Venda e Conrole de Caixa:"
            Height          =   435
            Index           =   23
            Left            =   120
            TabIndex        =   48
            Top             =   1320
            Width           =   3615
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Mensagem ECF"
            Height          =   195
            Index           =   18
            Left            =   120
            TabIndex        =   47
            Top             =   465
            Width           =   1125
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Identificador do Produto Impresso no Comprovante"
            Height          =   195
            Index           =   20
            Left            =   120
            TabIndex        =   46
            Top             =   900
            Width           =   3585
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "TIPO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   10
         Left            =   -70245
         TabIndex        =   13
         Top             =   735
         Width           =   645
      End
      Begin VB.TextBox txtFields 
         DataField       =   "INCIDENCIA"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   11
         Left            =   -67335
         TabIndex        =   14
         Top             =   735
         Width           =   645
      End
      Begin VB.TextBox txtFields 
         DataField       =   "caminhologo"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   13
         Left            =   -73680
         MaxLength       =   100
         TabIndex        =   17
         Top             =   1965
         Width           =   7005
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Codigo"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   0
         Left            =   -73725
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   615
         Width           =   660
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Nome"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   1
         Left            =   -72480
         TabIndex        =   2
         Top             =   615
         Width           =   5775
      End
      Begin VB.TextBox txtFields 
         DataField       =   "adm"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   2
         Left            =   -73725
         TabIndex        =   3
         Top             =   1110
         Width           =   4620
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ENDERECO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   3
         Left            =   -73725
         TabIndex        =   5
         Top             =   1605
         Width           =   4545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "BAIRRO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   4
         Left            =   -68880
         TabIndex        =   7
         Top             =   2100
         Width           =   2175
      End
      Begin VB.TextBox txtFields 
         DataField       =   "CIDADE"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   5
         Left            =   -73725
         TabIndex        =   6
         Top             =   2100
         Width           =   3720
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ESTADO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   6
         Left            =   -73725
         TabIndex        =   8
         Top             =   2595
         Width           =   2955
      End
      Begin VB.TextBox txtFields 
         DataField       =   "FONE"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   7
         Left            =   -73725
         TabIndex        =   9
         Top             =   3090
         Width           =   2220
      End
      Begin VB.TextBox txtFields 
         DataField       =   "CNPJ"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   8
         Left            =   -73725
         TabIndex        =   10
         Top             =   3585
         Width           =   2955
      End
      Begin VB.TextBox txtFields 
         DataField       =   "IE"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   9
         Left            =   -70080
         TabIndex        =   11
         Top             =   3585
         Width           =   2760
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "Data"
         DataSource      =   "dtgrupo"
         Height          =   285
         Left            =   -67830
         TabIndex        =   4
         Top             =   1110
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "JUROS"
         DataSource      =   "dtgrupo"
         Height          =   285
         Left            =   -73665
         TabIndex        =   38
         Top             =   735
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox3 
         DataField       =   "comissaoav"
         DataSource      =   "dtgrupo"
         Height          =   285
         Left            =   -73665
         TabIndex        =   15
         Top             =   1170
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox4 
         DataField       =   "comissaoap"
         DataSource      =   "dtgrupo"
         Height          =   285
         Left            =   -73665
         TabIndex        =   16
         Top             =   1515
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   4020
         Left            =   90
         TabIndex        =   50
         Top             =   405
         Width           =   8340
         _ExtentX        =   14711
         _ExtentY        =   7091
         _Version        =   393216
         Style           =   1
         Tabs            =   5
         TabsPerRow      =   5
         TabHeight       =   520
         TabCaption(0)   =   "Vendas"
         TabPicture(0)   =   "CadLojas.frx":1DDF
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "lblLabels(24)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "DataCombo1"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Check5"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Check6"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Check8"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "EstiloCotacao"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Frame4"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "cmdConfigurarGrid"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Check4"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Check1"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Check2"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Check3"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "Check11"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "Check10"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "Check12"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "Check15"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).ControlCount=   16
         TabCaption(1)   =   "Check-Out"
         TabPicture(1)   =   "CadLojas.frx":1DFB
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "lblLabels(14)"
         Tab(1).Control(1)=   "dcTabelaPrecoPadrao"
         Tab(1).ControlCount=   2
         TabCaption(2)   =   "O.S."
         TabPicture(2)   =   "CadLojas.frx":1E17
         Tab(2).ControlEnabled=   0   'False
         Tab(2).ControlCount=   0
         TabCaption(3)   =   "Multi-Loja"
         TabPicture(3)   =   "CadLojas.frx":1E33
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Check9"
         Tab(3).Control(1)=   "Check7"
         Tab(3).ControlCount=   2
         TabCaption(4)   =   "Gerais"
         TabPicture(4)   =   "CadLojas.frx":1E4F
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Check13"
         Tab(4).ControlCount=   1
         Begin VB.CheckBox Check15 
            Caption         =   "Permitir Venda Crediario em Atraso"
            DataField       =   "PermitirVendaCrediarioEmAtraso"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   4305
            TabIndex        =   78
            Top             =   1890
            Width           =   3345
         End
         Begin VB.CheckBox Check13 
            Caption         =   "Permitir Venda abaixo do preço de Custo"
            DataField       =   "PermitirVendaAbaixoCusto"
            DataSource      =   "dtgrupo"
            Height          =   390
            Left            =   -74715
            TabIndex        =   73
            Top             =   720
            Width           =   5730
         End
         Begin VB.CheckBox Check12 
            Caption         =   "Utilizar Controle de Limite no Crediario"
            DataField       =   "ControleLimiteCredito"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   4320
            TabIndex        =   72
            Top             =   1560
            Width           =   3345
         End
         Begin VB.CheckBox Check10 
            Caption         =   "Pedir confirmação ao limpar a tela de vendas."
            DataField       =   "ConfirmaLimpar"
            DataSource      =   "dtgrupo"
            Height          =   390
            Left            =   150
            TabIndex        =   67
            Top             =   2010
            Width           =   3585
         End
         Begin VB.CheckBox Check11 
            Caption         =   "Não Limpar a tela de venda ao gravar a venda."
            DataField       =   "NaoLimpaGravar"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   150
            TabIndex        =   66
            Top             =   2505
            Width           =   3705
         End
         Begin VB.CheckBox Check3 
            Caption         =   "Imprimir Nota em Ordem Alfabetica"
            DataField       =   "imprimirnotaordemalfa"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   150
            TabIndex        =   65
            Top             =   1290
            Width           =   3675
         End
         Begin VB.CheckBox Check2 
            Caption         =   "Possibilitar Alteração da Cotação"
            DataField       =   "possibilitaalteracaocotacao"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   150
            TabIndex        =   64
            Top             =   915
            Width           =   3675
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Exibir Clientes na Tela de Cotação"
            DataField       =   "exibirclientescotacao"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   150
            TabIndex        =   63
            Top             =   1650
            Width           =   2835
         End
         Begin VB.CheckBox Check4 
            Caption         =   "Imprimir Dados da Loja na Nota"
            DataField       =   "imprimirdadosdalojanota"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   150
            TabIndex        =   62
            Top             =   555
            Width           =   2610
         End
         Begin VB.CommandButton cmdConfigurarGrid 
            Caption         =   "Configurar Grid (Cotação/Orçamento/Venda)"
            Height          =   480
            Left            =   4290
            TabIndex        =   61
            Top             =   2190
            Width           =   3825
         End
         Begin VB.Frame Frame4 
            Caption         =   "Iniciar as telas de Vendas em:"
            Height          =   975
            Left            =   4275
            TabIndex        =   57
            Top             =   2730
            Width           =   3855
            Begin VB.OptionButton Opt 
               Caption         =   "Consuta de cotações"
               Height          =   195
               Index           =   3
               Left            =   120
               TabIndex        =   60
               Top             =   600
               Width           =   2055
            End
            Begin VB.OptionButton Opt 
               Caption         =   "Grade de produtos"
               Height          =   195
               Index           =   2
               Left            =   1920
               TabIndex        =   59
               Top             =   300
               Width           =   1695
            End
            Begin VB.OptionButton Opt 
               Caption         =   "Código Vendedor"
               Height          =   195
               Index           =   1
               Left            =   120
               TabIndex        =   58
               Top             =   300
               Width           =   1695
            End
         End
         Begin VB.CheckBox EstiloCotacao 
            Caption         =   "Cotação Estilo Check-Out"
            DataField       =   "estilocotacao"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   4320
            TabIndex        =   56
            Top             =   570
            Width           =   2550
         End
         Begin VB.CheckBox Check8 
            Caption         =   "Bloqueia a venda de produtos com estoque igual a zero."
            DataField       =   "BloqueiaProdutoZerado"
            DataSource      =   "dtgrupo"
            Height          =   390
            Left            =   4320
            TabIndex        =   55
            Top             =   840
            Width           =   3465
         End
         Begin VB.CheckBox Check6 
            Caption         =   "Possibilitar que o Vendedor Consulte suas Vendas na Tela de Cotação"
            DataField       =   "ConsultaVendasCotacao"
            DataSource      =   "dtgrupo"
            Height          =   390
            Left            =   150
            TabIndex        =   54
            Top             =   2865
            Width           =   3450
         End
         Begin VB.CheckBox Check5 
            Caption         =   "Possibiltar Forma de Pagto na Cotação"
            DataField       =   "formadepagamentocotacao"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   4320
            TabIndex        =   53
            Top             =   1245
            Width           =   3345
         End
         Begin VB.CheckBox Check7 
            Caption         =   "Possibiltar que no Módulo de Unificação se trabalhe com todas as lojas cadastradas"
            DataField       =   "ConsultarTodasLojas"
            DataSource      =   "dtgrupo"
            Height          =   390
            Left            =   -74850
            TabIndex        =   52
            Top             =   1425
            Width           =   6720
         End
         Begin VB.CheckBox Check9 
            Caption         =   "Ao receber produtos por transferência, zerar estoque negativo."
            DataField       =   "ZeraEstoqueNegativo"
            DataSource      =   "dtgrupo"
            Height          =   390
            Left            =   -74820
            TabIndex        =   51
            Top             =   780
            Width           =   5730
         End
         Begin MSDataListLib.DataCombo DataCombo1 
            Bindings        =   "CadLojas.frx":1E6B
            Height          =   315
            Left            =   1305
            TabIndex        =   68
            Top             =   3360
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "nome"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcTabelaPrecoPadrao 
            Bindings        =   "CadLojas.frx":1E82
            Height          =   315
            Left            =   -71940
            TabIndex        =   69
            Top             =   930
            Width           =   3885
            _ExtentX        =   6853
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "descricao"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Cliente Padrão"
            Height          =   195
            Index           =   24
            Left            =   165
            TabIndex        =   71
            Top             =   3450
            Width           =   1035
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Tabela de Preço P/ Cliente Check-Out"
            Height          =   195
            Index           =   14
            Left            =   -74820
            TabIndex        =   70
            Top             =   975
            Width           =   3660
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Desconto Máximo"
         Height          =   825
         Left            =   -72450
         TabIndex        =   74
         Top             =   1035
         Width           =   5910
         Begin VB.CheckBox Check14 
            Caption         =   "Utilizar Desc. Maximo Por Grupo/Usuario"
            DataField       =   "UtilizarDescMaximoGrupoProduto"
            DataSource      =   "dtgrupo"
            Height          =   270
            Left            =   90
            TabIndex        =   77
            Top             =   315
            Width           =   3330
         End
         Begin VB.TextBox txtFields 
            DataField       =   "descontomaximo"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   15
            Left            =   4290
            TabIndex        =   75
            Top             =   435
            Width           =   645
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "(%) Desconto Máximo Padrão"
            Height          =   195
            Index           =   21
            Left            =   3675
            TabIndex        =   76
            Top             =   210
            Width           =   2085
         End
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Juros de Atraso"
         Height          =   195
         Index           =   11
         Left            =   -74925
         TabIndex        =   44
         Top             =   750
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Tipo (  1-Valor  2-Percentual )"
         Height          =   195
         Index           =   12
         Left            =   -72420
         TabIndex        =   43
         Top             =   750
         Width           =   2070
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Incidencia (  1-Dia  2-Mês )"
         Height          =   195
         Index           =   13
         Left            =   -69375
         TabIndex        =   42
         Top             =   750
         Width           =   1905
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Comissão Avista"
         Height          =   195
         Index           =   15
         Left            =   -74925
         TabIndex        =   41
         Top             =   1245
         Width           =   1155
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Comissão Aprazo"
         Height          =   195
         Index           =   16
         Left            =   -74925
         TabIndex        =   40
         Top             =   1590
         Width           =   1215
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Caminho Logo"
         Height          =   195
         Index           =   19
         Left            =   -74925
         TabIndex        =   39
         Top             =   2010
         Width           =   1020
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Código da Loja:"
         Height          =   195
         Index           =   0
         Left            =   -74880
         TabIndex        =   37
         Top             =   630
         Width           =   1110
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Nome"
         Height          =   195
         Index           =   1
         Left            =   -72975
         TabIndex        =   36
         Top             =   630
         Width           =   420
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Data"
         Height          =   195
         Index           =   2
         Left            =   -68625
         TabIndex        =   35
         Top             =   1125
         Width           =   345
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Administrador"
         Height          =   195
         Index           =   3
         Left            =   -74880
         TabIndex        =   34
         Top             =   1125
         Width           =   945
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cidade"
         Height          =   195
         Index           =   4
         Left            =   -74880
         TabIndex        =   33
         Top             =   2115
         Width           =   495
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Bairro"
         Height          =   195
         Index           =   6
         Left            =   -69480
         TabIndex        =   32
         Top             =   2115
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Endereço"
         Height          =   195
         Index           =   7
         Left            =   -74880
         TabIndex        =   31
         Top             =   1620
         Width           =   690
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Estado"
         Height          =   195
         Index           =   5
         Left            =   -74880
         TabIndex        =   30
         Top             =   2610
         Width           =   495
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Fone"
         Height          =   195
         Index           =   8
         Left            =   -74880
         TabIndex        =   29
         Top             =   3105
         Width           =   360
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "CNPJ"
         Height          =   195
         Index           =   9
         Left            =   -74880
         TabIndex        =   28
         Top             =   3600
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "I.E."
         Height          =   195
         Index           =   10
         Left            =   -70440
         TabIndex        =   27
         Top             =   3600
         Width           =   240
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadLojas.frx":1E9B
      Height          =   1665
      Left            =   105
      TabIndex        =   0
      Top             =   120
      Width           =   8565
      _ExtentX        =   15108
      _ExtentY        =   2937
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14811135
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "Nome"
         Caption         =   "Nome"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "adm"
         Caption         =   "Administrador"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "atual"
         Caption         =   "Loja de Operação"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3644,788
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1844,787
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   1470,047
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtgrupo 
      Height          =   360
      Left            =   120
      Top             =   60
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   635
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   1
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc lojaAtual 
      Height          =   330
      Left            =   1320
      Top             =   0
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   25
      Top             =   6480
      Width           =   8535
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   2895
         Picture         =   "CadLojas.frx":1EB1
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   6285
         Picture         =   "CadLojas.frx":2925
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton btLojaAtual 
         Caption         =   "&Ativar Loja"
         Height          =   765
         Left            =   4590
         Picture         =   "CadLojas.frx":3527
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Appearance      =   0  'Flat
         Caption         =   "&Novo - F2"
         Height          =   765
         Left            =   1200
         MaskColor       =   &H00000000&
         Picture         =   "CadLojas.frx":414D
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   30
         TabIndex        =   26
         Top             =   120
         Width           =   8460
      End
   End
   Begin MSAdodcLib.Adodc clientes 
      Height          =   330
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select codigo,nome  from clientes where codigo is null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc AdoTabelas 
      Height          =   330
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select codigo,descricao  from tabeladepreco where codigo is null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Cliente Padrão"
      Height          =   195
      Index           =   17
      Left            =   0
      TabIndex        =   49
      Top             =   0
      Width           =   1035
   End
End
Attribute VB_Name = "cadlojas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub btLojaAtual_Click()
On Error GoTo dodfofdkj
lojaAtual.Refresh
tabPrincipal.TabVisible(0) = True
With dtgrupo.Recordset
     nCodigoAtiva = !Codigo
     .MoveFirst
     While Not .EOF
               !atual = "N"
               .Update
               .MoveNext
     Wend
     .MoveFirst
     .Find ("codigo=" & nCodigoAtiva)
     !atual = "S"
     .Update
End With
Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Check14_Click()
If Check14.Value = 1 Then
   txtFields(15) = ""
   txtFields(15).Enabled = False
Else
   txtFields(15).Enabled = True
End If
   
    
End Sub

Private Sub Check14_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtFields(15).SetFocus
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdConfigurarGrid_Click()
  Form1.Abre_Modulo_Venda ("ConfiguradorLayOut")
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Data1_Reposition()
            Data1.Caption = "Registro " & Data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    With dtsubgrupo.Recordset
         !CODGRUPO = txtFields(0)
    End With
    If DataGrid2.Col = 1 Then
        SendKeys "{DOWN}" + "{LEFT}"
    End If
End If
End Sub

Private Sub datPrimaryRS_Error(DataErr As Integer, Response As Integer)
MsgBox "Data error event hit err:" & Description
End Sub

 

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBGrid1_OnAddNew()
 Data1.Recordset!CODGRUPO = txtFields(0)
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Combo2.SetFocus
End If
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtFields(12).SetFocus
End If
End Sub

Private Sub dtsubgrupo_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
            With dtsubgrupo.Recordset
                 dtsubgrupo.Caption = "Registro " & .AbsolutePosition
            End With
            
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo dkfjdkjk
If dtgrupo.Recordset.AbsolutePosition > 0 Then
  
  With Clientes.Recordset
        If .RecordCount > 0 Then
       .MoveFirst
       .Find ("NOME='" & DataCombo1 & "'")
       If Not .EOF Then
          dtgrupo.Recordset!clientepadrao = !Codigo
          dtgrupo.Recordset.Update
       Else
          MsgBox "Cliente não localizado", vbExclamation
          DataCombo1 = ""
       End If
       End If
  End With
  
  
End If
Exit Sub
dkfjdkjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo DKFJDKFJK
     DoEvents
     Clientes.RecordSource = "SELECT CODIGO,NOME FROM CLIENTES WHERE LOJA=" & dtgrupo.Recordset!Codigo
     Clientes.Refresh
Exit Sub
DKFJDKFJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_Click(Area As Integer)

End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo DKFJDKFJK
    With dtgrupo.Recordset
        If !FocoInicial = "1" Then
            opt(1).Value = True
            opt(2).Value = False
            opt(3).Value = False
        ElseIf !FocoInicial = "2" Then
            opt(1).Value = False
            opt(2).Value = True
            opt(3).Value = False
        ElseIf !FocoInicial = "3" Then
            opt(1).Value = False
            opt(2).Value = False
            opt(3).Value = True
        Else
            opt(1).Value = False
            opt(2).Value = False
            opt(3).Value = False
        End If
    
        
        Clientes.RecordSource = "select * from clientes where loja=" & dtgrupo.Recordset!Codigo
        Clientes.Refresh
        AdoTabelas.RecordSource = "select codigo,descricao from tabeladepreco where loja=" & dtgrupo.Recordset!Codigo
        AdoTabelas.Refresh
        If Not IsNull(dtgrupo.Recordset!clientepadrao) Then
            If dtgrupo.Recordset!clientepadrao > 0 Then
                DoEvents
                If Clientes.Recordset.RecordCount > 0 Then
                    DataCombo1.BoundText = dtgrupo.Recordset!clientepadrao
                End If
            Else
                DataCombo1.Text = ""
            End If
        Else
            DataCombo1.Text = ""
        End If
        If Not IsNull(!TabelaPrecoPadraoClienteCheckOut) Then
             dcTabelaPrecoPadrao.BoundText = !TabelaPrecoPadraoClienteCheckOut
        Else
            dcTabelaPrecoPadrao = ""
        End If
    End With


    If Not IsNull(dtgrupo.Recordset!Codigo) Then
      If Len(Trim(dtgrupo.Recordset!Codigo)) > 0 Then
         Clientes.RecordSource = "SELECT CODIGO,NOME FROM CLIENTES WHERE LOJA=" & dtgrupo.Recordset!Codigo
         Clientes.Refresh
      End If
    End If


Exit Sub
DKFJDKFJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcTabelaPrecoPadrao_LostFocus()
On Error GoTo sdksjdk


With dtgrupo.Recordset
     If .AbsolutePosition > 0 Then
         If IsNumeric(dcTabelaPrecoPadrao.BoundText) Then
            !TabelaPrecoPadraoClienteCheckOut = dcTabelaPrecoPadrao.BoundText
            .Update
         End If
     End If
End With

Exit Sub
sdksjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo sdjdfjk
If Form1.lojaAtual.Recordset.RecordCount > 0 Then
    nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
            Clientes.RecordSource = "select * from clientes where loja=" & Form1.lojaAtual.Recordset!Codigo
            Clientes.Refresh
            AdoTabelas.RecordSource = "select codigo,descricao from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!Codigo
            AdoTabelas.Refresh
            If dtgrupo.Recordset.AbsolutePosition > 0 Then
                If Not IsNull(dtgrupo.Recordset!TabelaPrecoPadraoClienteCheckOut) Then
                   dcTabelaPrecoPadrao.BoundText = dtgrupo.Recordset!TabelaPrecoPadraoClienteCheckOut
                End If
                If Not IsNull(dtgrupo.Recordset!clientepadrao) Then
                   If dtgrupo.Recordset!clientepadrao > 0 Then
                      DataCombo1.BoundText = dtgrupo.Recordset!clientepadrao
                   End If
                End If
            End If
            
End If
cmdAdd.SetFocus
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
    LiberaCadastroLoja = "N"
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
  Form1.lojaAtual.Refresh
  If Form1.lojaAtual.Recordset.RecordCount = 0 Then
    MsgBox "Para iniciar o trabalho é necessário o cadastro de uma loja", vbInformation, "Cadastro de Lojas"
    End
  Else
      With Form1.lojaAtual.Recordset
           .MoveFirst
           .Find ("atual='S'")
           If .EOF Then
              .MoveFirst
              !atual = "S"
              .Update
           End If
      End With
  End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr
tabPrincipal.TabVisible(0) = True
With dtgrupo.Recordset
    If .RecordCount > 0 Then
        .MoveLast
    End If
    .AddNew
    txtFields(1).SetFocus
End With
Exit Sub
AddErr:
MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
With dtgrupo.Recordset
 If .RecordCount > 0 And .AbsolutePosition > 0 Then
 nRet = MsgBox("Confirma exclusão do grupo ?", vbYesNo, "Cadastro de Grupos e Sub-grupos")
    .Delete
    .MoveNext
 End If
  
End With
Exit Sub
DeleteErr:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
tabPrincipal.TabVisible(0) = True
With dtgrupo.Recordset
    nTotal = .RecordCount
    nRegistroatual = .AbsolutePosition
    If opt(1).Value = True Then
        !FocoInicial = "1"
    ElseIf opt(2).Value = True Then
        !FocoInicial = "2"
    ElseIf opt(3).Value = True Then
        !FocoInicial = "3"
    End If
    
    If Len(Trim(DataCombo1)) <= 0 Then
        !clientepadrao = 0
    End If
    
    .Update
    .Requery
    If nTotal = nRegistroatual Then
        .MoveLast
    Else
        .Move nRegistroatual - 1, 1
    End If
    If Not IsNull(!TabelaPrecoPadraoClienteCheckOut) Then
       dcTabelaPrecoPadrao.BoundText = !TabelaPrecoPadraoClienteCheckOut
    End If
End With
Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub MaskEdBox1_GotFocus()
        MaskEdBox1.Mask = "99/99/99"
        MaskEdBox1.SelStart = 0
        MaskEdBox1.SelLength = Len(MaskEdBox1)
        
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtFields(2).SetFocus
End If
End Sub

Private Sub MaskEdBox1_LostFocus()

MaskEdBox1.Mask = ""
If Not IsDate(MaskEdBox1) Then
    MaskEdBox1 = Date
    
End If
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtFields(10).SetFocus
End If
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  MaskEdBox4.SetFocus
End If
End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Check14.SetFocus
End If
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
            If Index = 0 Then
               txtFields(1).SetFocus
            ElseIf Index = 1 Then
                    MaskEdBox1.SetFocus
            ElseIf Index >= 2 And Index <= 8 Or Index = 10 Or Index = 12 Then
                   txtFields(Index + 1).SetFocus
            ElseIf Index = 9 Then
                    MaskEdBox2.SetFocus
            ElseIf Index = 11 Then
                    MaskEdBox3.SetFocus
            ElseIf Index = 15 Then
                  txtFields(13).SetFocus
            ElseIf Index = 13 Then
                cmdUpdate.SetFocus
            End If
            End If
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub
