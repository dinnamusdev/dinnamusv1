VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form ConsultarEstoque 
   BackColor       =   &H00D1E0E2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tabela de Preço "
   ClientHeight    =   8295
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10305
   Icon            =   "ConsultarEstoque.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8295
   ScaleWidth      =   10305
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdTerminal 
      Caption         =   "Terminal Pesquisa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   5370
      TabIndex        =   51
      Top             =   210
      Width           =   1920
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   2220
      Left            =   180
      TabIndex        =   32
      Top             =   4980
      Width           =   7395
      _ExtentX        =   13044
      _ExtentY        =   3916
      _Version        =   393216
      TabHeight       =   520
      TabCaption(0)   =   "Info. Última Venda"
      TabPicture(0)   =   "ConsultarEstoque.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lbInformações"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label6"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Info. Última Compra"
      TabPicture(1)   =   "ConsultarEstoque.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lbInfCompra"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Dados Gerais"
      TabPicture(2)   =   "ConsultarEstoque.frx":1D32
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "cbCampoCalc"
      Tab(2).Control(1)=   "dcTabelas"
      Tab(2).Control(2)=   "cmdAtualizar"
      Tab(2).Control(3)=   "mskPrcCompra"
      Tab(2).Control(4)=   "lblDadosGerais"
      Tab(2).Control(5)=   "mskPrcCusto"
      Tab(2).Control(6)=   "mskLucro"
      Tab(2).Control(7)=   "Label10(4)"
      Tab(2).Control(8)=   "Label10(3)"
      Tab(2).Control(9)=   "Label10(2)"
      Tab(2).Control(10)=   "Label10(1)"
      Tab(2).Control(11)=   "Label10(0)"
      Tab(2).ControlCount=   12
      Begin VB.ComboBox cbCampoCalc 
         Height          =   315
         ItemData        =   "ConsultarEstoque.frx":1D4E
         Left            =   -70305
         List            =   "ConsultarEstoque.frx":1D58
         Style           =   2  'Dropdown List
         TabIndex        =   43
         Top             =   810
         Width           =   1425
      End
      Begin MSDataListLib.DataCombo dcTabelas 
         Height          =   315
         Left            =   -73740
         TabIndex        =   42
         Top             =   810
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.CommandButton cmdAtualizar 
         Caption         =   "At.Preco"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   -68850
         TabIndex        =   44
         Top             =   810
         Width           =   1110
      End
      Begin MSMask.MaskEdBox mskPrcCompra 
         Height          =   285
         Left            =   -73740
         TabIndex        =   39
         Top             =   405
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   503
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.TextBox lblDadosGerais 
         BackColor       =   &H00C7CDD1&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   -74895
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   37
         Top             =   1260
         Width           =   7230
      End
      Begin MSMask.MaskEdBox mskPrcCusto 
         Height          =   285
         Left            =   -71055
         TabIndex        =   40
         Top             =   390
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   503
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskLucro 
         Height          =   285
         Left            =   -68910
         TabIndex        =   41
         Top             =   390
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   503
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Calc.Usando"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   -71445
         TabIndex        =   48
         Top             =   870
         Width           =   1095
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tab.Preco"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   -74835
         TabIndex        =   47
         Top             =   870
         Width           =   900
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Lucrat."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   -69720
         TabIndex        =   46
         Top             =   435
         Width           =   750
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Prc/Custo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   -72315
         TabIndex        =   45
         Top             =   435
         Width           =   1050
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Prc/Compra"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   -74805
         TabIndex        =   38
         Top             =   450
         Width           =   1020
      End
      Begin VB.Label lbInfCompra 
         BackColor       =   &H00C7CDD1&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1425
         Left            =   -74805
         TabIndex        =   36
         Top             =   465
         Width           =   6945
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   5310
         TabIndex        =   35
         Top             =   -4875
         Width           =   720
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   255
         TabIndex        =   34
         Top             =   0
         Width           =   45
      End
      Begin VB.Label lbInformações 
         BackColor       =   &H00C7CDD1&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1425
         Left            =   105
         TabIndex        =   33
         Top             =   405
         Width           =   7170
      End
   End
   Begin VB.CommandButton btExibir 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exibir"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6360
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   4612
      Width           =   1095
   End
   Begin VB.OptionButton optExibir 
      Caption         =   "Inf. Compras e Transferências"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   1
      Left            =   2760
      TabIndex        =   30
      Top             =   4632
      Width           =   2895
   End
   Begin VB.OptionButton optExibir 
      Caption         =   "Inf. Compras e Vendas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   0
      Left            =   480
      TabIndex        =   29
      Top             =   4632
      Value           =   -1  'True
      Width           =   2295
   End
   Begin VB.PictureBox picimagem 
      DataField       =   "FOTO"
      DataSource      =   "data10"
      Height          =   2250
      Left            =   7680
      ScaleHeight     =   2190
      ScaleWidth      =   2355
      TabIndex        =   26
      Top             =   4800
      Width           =   2415
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Movimentação de Estoque - F9"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   460
      Left            =   2700
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   7620
      Width           =   1320
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Posição de Estoque - F10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   460
      Left            =   1260
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   7620
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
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
      Left            =   8880
      Picture         =   "ConsultarEstoque.frx":1D73
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   7350
      Width           =   1095
   End
   Begin VB.Frame fraPrecos 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Tabela de Preços"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   650
      Left            =   7305
      TabIndex        =   17
      Top             =   0
      Visible         =   0   'False
      Width           =   2895
      Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
         Bindings        =   "ConsultarEstoque.frx":2975
         Height          =   330
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   2640
         _ExtentX        =   4657
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Frame fraProdutos 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Parâmetros da Consulta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   120
      TabIndex        =   6
      Top             =   600
      Width           =   5175
      Begin VB.TextBox Text3 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1155
         TabIndex        =   20
         Top             =   315
         Width           =   3840
      End
      Begin VB.TextBox CODFORN 
         Height          =   315
         Left            =   1155
         TabIndex        =   14
         Top             =   1500
         Width           =   495
      End
      Begin VB.TextBox CODSUBGRUPO 
         Height          =   315
         Left            =   1155
         TabIndex        =   8
         Top             =   1095
         Width           =   495
      End
      Begin VB.TextBox CODGRUPO 
         Height          =   315
         Left            =   1155
         TabIndex        =   7
         Top             =   705
         Width           =   495
      End
      Begin MSDataListLib.DataCombo grupoatual 
         Bindings        =   "ConsultarEstoque.frx":2991
         Height          =   315
         Left            =   1650
         TabIndex        =   9
         Top             =   705
         Width           =   3360
         _ExtentX        =   5927
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "ConsultarEstoque.frx":29A5
         Height          =   315
         Left            =   1650
         TabIndex        =   10
         Top             =   1095
         Width           =   3360
         _ExtentX        =   5927
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Bindings        =   "ConsultarEstoque.frx":29BC
         Height          =   315
         Left            =   1650
         TabIndex        =   15
         Top             =   1500
         Width           =   3360
         _ExtentX        =   5927
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   16
         Top             =   1560
         Width           =   1035
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Produto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   375
         Width           =   675
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grupo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   12
         Top             =   765
         Width           =   585
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Grupo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   1155
         Width           =   975
      End
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "ConsultarEstoque.frx":29D5
      Height          =   1815
      Left            =   5430
      TabIndex        =   2
      Top             =   705
      Width           =   4800
      _ExtentX        =   8467
      _ExtentY        =   3201
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codpord"
         Caption         =   "Cod."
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
      BeginProperty Column01 
         DataField       =   "nome"
         Caption         =   "Descrição"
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
         MarqueeStyle    =   4
         Locked          =   -1  'True
         BeginProperty Column00 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   3600
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "ConsultarEstoque.frx":29EA
      Height          =   1395
      Left            =   195
      TabIndex        =   0
      Top             =   3090
      Width           =   6345
      _ExtentX        =   11192
      _ExtentY        =   2461
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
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
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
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
         MarqueeStyle    =   4
         Locked          =   -1  'True
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc itenstab2 
      Height          =   330
      Left            =   4800
      Top             =   3480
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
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
   Begin MSAdodcLib.Adodc grade2 
      Height          =   360
      Left            =   4335
      Top             =   3495
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   3780
      TabIndex        =   4
      Text            =   "S"
      Top             =   3810
      Visible         =   0   'False
      Width           =   1170
   End
   Begin MSAdodcLib.Adodc itenstabpreco 
      Height          =   360
      Left            =   4020
      Top             =   3660
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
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
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   4485
      Top             =   3285
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc data10 
      Height          =   330
      Left            =   4680
      Top             =   3915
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   4470
      Top             =   3600
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from TabeladePreco"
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
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   5250
      TabIndex        =   1
      Top             =   3360
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox chaveidprod 
      DataField       =   "Codigo"
      DataSource      =   "data10"
      Height          =   300
      Left            =   4950
      TabIndex        =   3
      Top             =   3555
      Visible         =   0   'False
      Width           =   900
   End
   Begin MSAdodcLib.Adodc fornecedor 
      Height          =   330
      Left            =   4695
      Top             =   3510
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * from fornecedores where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc subgrupo 
      Height          =   330
      Left            =   4800
      Top             =   3840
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * from subgrupo order by descricao"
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
   Begin MSAdodcLib.Adodc Grupo 
      Height          =   330
      Left            =   4815
      Top             =   3810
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * from grupo where codigo=null"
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
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   360
      Left            =   2760
      Top             =   3720
      Visible         =   0   'False
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   635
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
   Begin MSDataGridLib.DataGrid dbgEstoque 
      Bindings        =   "ConsultarEstoque.frx":2A07
      Height          =   1395
      Left            =   6555
      TabIndex        =   49
      Top             =   3090
      Width           =   3450
      _ExtentX        =   6085
      _ExtentY        =   2461
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "NomeFilial"
         Caption         =   "Local"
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
      BeginProperty Column01 
         DataField       =   "Estoque"
         Caption         =   "Estoque"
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
         MarqueeStyle    =   4
         Locked          =   -1  'True
         BeginProperty Column00 
            ColumnWidth     =   1785,26
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1005,165
         EndProperty
      EndProperty
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Estoque"
      DataField       =   "nome"
      DataSource      =   "data10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   6555
      TabIndex        =   50
      Top             =   2745
      Width           =   3465
   End
   Begin VB.Label Label7 
      BackColor       =   &H00C7CDD1&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   360
      TabIndex        =   28
      Top             =   4575
      Width           =   7120
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Foto do Produto:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   7680
      TabIndex        =   27
      Top             =   4560
      Width           =   1365
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   810
      Left            =   420
      Picture         =   "ConsultarEstoque.frx":2A24
      Top             =   7350
      Width           =   3765
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   945
      Left            =   120
      TabIndex        =   21
      Top             =   7290
      Width           =   10140
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Consulta Rápida de Produtos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   120
      TabIndex        =   19
      Top             =   120
      Width           =   5070
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      DataField       =   "nome"
      DataSource      =   "data10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   345
      Left            =   195
      TabIndex        =   5
      Top             =   2745
      Width           =   6360
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C7CDD1&
      BorderStyle     =   1  'Fixed Single
      Height          =   4635
      Left            =   60
      TabIndex        =   25
      Top             =   2595
      Width           =   10110
   End
End
Attribute VB_Name = "ConsultarEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDao As New DAO_DinnamuS.conexao
Public ncodproduto As Double

Private Sub btExibir_Click()
On Error GoTo skskjd
        If data10.Recordset.RecordCount > o Then
            Label6 = "Informações:"
            Label8 = "Informações:"
            If optExibir(0).Value = True Then
                adoConsulta.RecordSource = "SELECT TOP 1 dadosorc.codigo AS Codigoorc, dadosorc.data, cadproduto.Codigo, itensorc.quantidade, dadosorc.codcliente, dadosorc.cliente, dadosorc.codvendedor, " & _
                "dadosorc.vendedor FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN dadosorc INNER JOIN " & _
                "itensorc ON dadosorc.codigo = itensorc.codigo ON itensgradeproduto.chaveunica = itensorc.codprod WHERE (dadosorc.recebido = 'S') " & _
                "AND cadproduto.Codigo=" & data10.Recordset!codpord & " " & _
                "GROUP BY dadosorc.data, dadosorc.codigo, cadproduto.Codigo, itensorc.quantidade, dadosorc.codcliente, dadosorc.cliente, dadosorc.codvendedor, dadosorc.vendedor ORDER BY dadosorc.data"
                adoConsulta.Refresh
                If adoConsulta.Recordset.RecordCount > 0 Then
                    Label6 = "Informações da Última Venda"
                    adoConsulta.Recordset.MoveFirst
                    lbInformações.Caption = " Data : " & adoConsulta.Recordset!Data & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Codigo da Venda: " & adoConsulta.Recordset!CodigoOrc & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Quantidade Vendida: " & adoConsulta.Recordset!Quantidade & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Cliente: " & adoConsulta.Recordset!CodCliente & " - " & adoConsulta.Recordset!cliente & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Vendedor: " & adoConsulta.Recordset!CODVENDEDOR & " - " & adoConsulta.Recordset!Vendedor
                Else
                    lbInformações.Caption = "Nenhuma Venda Encontrada."
                End If
            ElseIf optExibir(1).Value = True Then
                adoConsulta.RecordSource = "SELECT     TOP 1 DadosTransf.codigo AS CODTRANSF, DadosTransf.data, cadproduto.Codigo, ItensMovTrans.quantidade, DadosTransf.resposavel, DadosTransf.lojadestino, Lojas.Nome " & _
                "FROM cadproduto INNER JOIN itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN DadosTransf INNER JOIN " & _
                "ItensMovTrans ON DadosTransf.codigo = ItensMovTrans.codigo ON itensgradeproduto.chaveunica = ItensMovTrans.codprod INNER JOIN Lojas ON DadosTransf.lojadestino = Lojas.codigo " & _
                "WHERE (cadproduto.Codigo = " & data10.Recordset!codpord & ") AND  (DadosTransf.feito = 'S') GROUP BY DadosTransf.codigo, DadosTransf.data, cadproduto.Codigo, DadosTransf.resposavel, " & _
                "ItensMovTrans.quantidade, DadosTransf.resposavel, DadosTransf.lojadestino, Lojas.Nome ORDER BY DadosTransf.data DESC"
                adoConsulta.Refresh
                If adoConsulta.Recordset.RecordCount > 0 Then
                    Label6 = "Informações da Última Transferência"
                    adoConsulta.Recordset.MoveFirst
                    lbInformações.Caption = " Data : " & adoConsulta.Recordset!Data & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Codigo da Transferência: " & adoConsulta.Recordset!CODTRANSF & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Quantidade Transferida: " & adoConsulta.Recordset!Quantidade & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Loja de Destino: " & adoConsulta.Recordset!LojaDestino & " - " & adoConsulta.Recordset!nome & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Responsável: " & adoConsulta.Recordset!resposavel
                End If
            End If
            adoConsulta.RecordSource = "SELECT TOP 1 dadosPed.codigo AS CodPedido, dadosPed.data, cadproduto.Codigo, cadproduto.nome, ItensPed.quantidade, dadosPed.codvendedor, " & _
            "dadosPed.vendedor, dadosPed.codcliente, dadosPed.cliente FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN dadosPed INNER JOIN " & _
            "ItensPed ON dadosPed.codigo = ItensPed.codigo ON itensgradeproduto.chaveunica = ItensPed.codprod WHERE (dadosPed.recebido = 'S') AND cadproduto.Codigo=" & data10.Recordset!codpord & " " & _
            "GROUP BY dadosPed.data, dadosPed.codigo, cadproduto.Codigo, cadproduto.nome, ItensPed.quantidade, dadosPed.codvendedor, dadosPed.vendedor, " & _
            "dadosPed.codcliente, dadosPed.cliente, dadosPed.recebido ORDER BY dadosPed.data DESC"
            adoConsulta.Refresh
            If adoConsulta.Recordset.RecordCount > 0 Then
                Label8 = "Informações da Última Compra"
                adoConsulta.Recordset.MoveFirst
                lbInfCompra.Caption = " Data : " & adoConsulta.Recordset!Data & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Codigo da Nota: " & adoConsulta.Recordset!CodPedido & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Quantidade Comprada: " & adoConsulta.Recordset!Quantidade & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Fornecedor: " & adoConsulta.Recordset!CodCliente & " - " & adoConsulta.Recordset!cliente & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Comprador: " & adoConsulta.Recordset!CODVENDEDOR & " - " & adoConsulta.Recordset!Vendedor
            End If
        End If
Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCampoCalc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub chaveidprod_Change()
On Error GoTo erkjek
        DoEvents
        If data10.Recordset.RecordCount > 0 Then
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & RetornaCodigoLojaMatriz & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            DoEvents
        Else
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & RetornaCodigoLojaMatriz & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
            DoEvents
        End If
        gradedeprodutos.Columns(0).Width = 800
        gradedeprodutos.Columns(1).Width = 800
        gradedeprodutos.Columns(2).Visible = False
        gradedeprodutos.Columns(3).Width = 1500
        gradedeprodutos.Columns(4).Width = 1500
        gradedeprodutos.Columns(5).Width = 1000
        gradedeprodutos.Columns(6).Width = 1000
        gradedeprodutos.Columns(7).Width = 1000
        gradedeprodutos.Columns(7).NumberFormat = "0.00 "
        gradedeprodutos.Columns(7).Alignment = dbgRight
        gradedeprodutos.Columns(8).Width = 700
        gradedeprodutos.Columns(9).Width = 1000
        gradedeprodutos.Refresh
        DoEvents
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAtualizar_Click()
On Error GoTo ksdjskj
If tabeladegrades.Recordset.AbsolutePosition > 0 Then
    Dim nPrecoBase As Currency
    Dim nPercLucro As Currency
    If cbCampoCalc = "Prc.Compra" Then
        If Not IsNumeric(mskPrcCompra) Then
            MsgBox "informe um preço de compra válido", vbExclamation
            Exit Sub
        Else
            nPrecoBase = mskPrcCompra
        End If
    ElseIf cbCampoCalc = "Prc.Custo" Then
        If Not IsNumeric(mskPrcCusto) Then
            MsgBox "informe um preço de custo válido", vbExclamation
            Exit Sub
        Else
            nPrecoBase = mskPrcCusto
        End If
    End If
    
    If Not IsNumeric(mskLucro) Then
        MsgBox "informe um lucro válido", vbExclamation
        Exit Sub
    Else
       nPercLucro = mskLucro
    End If
    
    
    Dim nPrecoFinal As Currency
    
    
    nPrecoFinal = nPrecoBase + Round2(nPrecoBase * nPercLucro / 100, 2)
    If MsgBox("O Preço final desse produto será R$ " & Format(nPrecoFinal, "##,##0.00") & vbCrLf & vbCrLf & "Confirma a atualização?", vbQuestion + vbYesNo) = vbYes Then
            If AtualizarPreco(CInt(dcTabelas.BoundText), tabeladegrades.Recordset.Fields("chaveunica").Value, CCur(mskPrcCusto), CCur(mskPrcCompra), nPercLucro, nPrecoFinal) Then
                MsgBox "Preço atualizado com sucesso", vbInformation
                data10.Refresh
                DBGRID5_RowColChange 0, 0
            Else
                MsgBox "Não foi possível atualizar o Preço ", vbExclamation
            End If
    End If

End If
Exit Sub
ksdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdTerminal_Click()
cmdTerminal.Enabled = False
frmTerminalConsulta.Show , Me
Text3 = ""
Text3.SetFocus
End Sub

Private Sub Command1_Click()
If MsgBox("Deseja fechar a tela de consulta de estoque?", vbYesNo + vbQuestion) = vbYes Then
   Unload Me
End If
End Sub

Private Sub Command2_Click()
    RelPosEst.TIPO = "MOVIESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command5_Click()
    RelPosEst.TIPO = "POSESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub DBGRID5_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   gradedeprodutos.SetFocus
   SendKeys "{home}"
End If
If KeyAscii = 13 Then
   gradedeprodutos.SetFocus
   SendKeys "{right}"
End If
If KeyAscii = vbKeyBack Then
   Text3.SetFocus
End If
End Sub


Private Sub DBGRID5_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skskjd
        If data10.Recordset.RecordCount > 0 Then
            DoEvents
            lbInformações.Caption = ""
            lbInfCompra.Caption = ""
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, Tabeladepreco.Descricao AS Tabela,itenstabelapreco.ultimamodificacao FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & RetornaCodigoLojaMatriz & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            gradedeprodutos.Refresh
            DoEvents
            
            mskLucro = IIf(IsNull(data10.Recordset.Fields("margemdelucro").Value), 0, data10.Recordset.Fields("margemdelucro").Value)
            mskPrcCompra = IIf(IsNull(data10.Recordset.Fields("precodecompra").Value), 0, data10.Recordset.Fields("precodecompra").Value)
            mskPrcCusto = IIf(IsNull(data10.Recordset.Fields("ultimopreco").Value), 0, data10.Recordset.Fields("ultimopreco").Value)
            
            gradedeprodutos.Columns(0).Width = 800
            gradedeprodutos.Columns(1).Width = 800
            gradedeprodutos.Columns(2).Visible = False
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1500
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1000
            gradedeprodutos.Columns(7).Width = 1000
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Width = 700
            gradedeprodutos.Columns(9).Width = 1000
            gradedeprodutos.Refresh
            DoEvents
            If Not data10.Recordset.EOF Then
                If Len(data10.Recordset!foto) = 0 Then
                    Me.picimagem.Picture = LoadPicture("")
                End If
            End If
            Label6 = "Informações:"
            Label8 = "Informações:"
        End If
Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcTabelas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Activate()
On Error GoTo skskjd

    
    itenstabpreco.Refresh
    Label6 = "Informações:"
    Label8 = "Informações:"
    CODGRUPO.Text = "0"
    grupoatual.Text = "TODOS"
    CODSUBGRUPO.Text = "0"
    DataCombo1 = "TODOS"
    CODFORN.Text = "0"
    DataCombo2 = "TODOS"
    Grupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & RetornaCodigoLojaMatriz
    Grupo.Refresh
    
    If Text1 = "S" Then
    
        InicializarCB_Tabelas
        
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & RetornaCodigoLojaMatriz
        tabeladepreco.Refresh
        If tabeladepreco.Recordset.RecordCount = 0 Then
           MsgBox "Não existe tabela de Preço.", vbCritical
           Unload Me
           Exit Sub
        Else
            dcTabelas.BoundText = tabeladepreco.Recordset!Codigo
            tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
            cbCampoCalc.ListIndex = 0
            TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda,itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela , Itenstabelapreco.ultimamodificacao FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & RetornaCodigoLojaMatriz & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 800
            gradedeprodutos.Columns(1).Width = 800
            gradedeprodutos.Columns(2).Visible = False
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1500
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1000
            gradedeprodutos.Columns(7).Width = 1000
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Width = 700
            gradedeprodutos.Columns(9).Width = 1000
            
            gradedeprodutos.Refresh
        End If
        Text3.SetFocus
        
        If VerificaAcesso("MudarPreco", , True, "Troca de Preco - Liberação com Senha") = 0 Then
            SSTab1.TabVisible(2) = False
        Else
            SSTab1.TabVisible(2) = True
        End If
        
Exit Sub
skjsdjksd:
MsgBox Err.Description

        
        
    Else
        Text1 = "S"
    End If

Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
    nRet = VerificaAcesso(Me.name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    
    dDao.AbrirConexaoUniversal True
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDao.FechaConexaoUniversal , True
End
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   Text3.SetFocus
End If
   
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
   Produto = ""
   Produto.SetFocus
End If
End Sub

Function CriaPrecosDaTabela(nCodigoProdutoGrade As Double) As Integer
On Error GoTo dkdfkj

grade2.RecordSource = "select * from itensgradeproduto where codigo=" & nCodigoProdutoGrade
grade2.Refresh
If grade2.Recordset.RecordCount > 0 Then
   With grade2.Recordset
        .MoveFirst
        While Not .EOF
                  nChaveunica = !ChaveUnica
                  With itenstabpreco.Recordset
                       itenstab2.RecordSource = "select chaveunica from itenstabelapreco  where codigoproduto=" & nChaveunica & " and codigo=" & Val(TABELAATIVA)
                       itenstab2.Refresh
                       If itenstab2.Recordset.RecordCount = 0 Then
                          .AddNew
                          !CodigoProduto = nChaveunica
                          !precovenda = 0
                          !Codigo = Val(TABELAATIVA)
                       .Update
                       End If
                  End With
                  .MoveNext
        Wend
   End With
End If
CriaPrecos = 0

Exit Function
dkdfkj:
MsgBox Err.Description
Resume Next
End Function



Private Sub Gradedeprodutos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskj

With tabeladegrades.Recordset
     If .AbsolutePosition > 0 Then
        Dim cDadosProduto As String
        cDadosProduto = DadosGeraisDoProduto(.Fields("Codigo").Value, .Fields("Chaveunica").Value)
        lblDadosGerais = cDadosProduto
     End If
End With

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub mskLucro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskPrcCompra_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskPrcCusto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub tabelaPrecoAtiva_Change()
On Error GoTo skjsdjksd
    If Not tabeladegrades.Recordset.EOF Then
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & RetornaCodigoLojaMatriz & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 800
            gradedeprodutos.Columns(1).Width = 800
            gradedeprodutos.Columns(2).Visible = False
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1500
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1000
            gradedeprodutos.Columns(7).Width = 1000
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Width = 700
            'gradedeprodutos.Columns(9).Width = 1000
            gradedeprodutos.Refresh
    End If
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)
On Error GoTo skjsdjksd
  
  
     If KeyAscii = 13 Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & RetornaCodigoLojaMatriz
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & RetornaCodigoLojaMatriz
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & RetornaCodigoLojaMatriz
            tabeladepreco.Refresh
        End If
        gradedeprodutos.SetFocus
     End If
        
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text3_GotFocus()

Text3.SelStart = 0
Text3.SelLength = Len(Text3)
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
If KeyAscii = 27 Then
    Command1_Click
    Exit Sub
End If
If Not cmdTerminal.Enabled Then
    If Not Chr(KeyAscii) Like "[0-9]" And KeyAscii <> 13 Then
       KeyAscii = 0
       Exit Sub
    End If
End If

If KeyAscii = 13 Then
    ncodproduto = 0
    lbInformações.Caption = ""
    lbInfCompra.Caption = ""
    
    Dim pProduto As New Produto
    
    Set pProduto = FuncoesExtras_LocalizarProduto(RetornaCodigoLojaMatriz, tabeladepreco.Recordset!ChaveUnica, Text3, , cmdTerminal.Enabled)
    If pProduto.CP_Codigo > 0 Then
        Text3 = pProduto.CP_Nome
        frmTerminalConsulta.txtProduto = pProduto.CP_Nome
        Dim cTabelaTerminal As String
        cTabelaTerminal = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("terminalpesquisa_tabelas").Value), "", Form1.lojaAtual.Recordset.Fields("terminalpesquisa_tabelas").Value)
        If cTabelaTerminal = "" Then
           frmTerminalConsulta.txtPreco = pProduto.ITP_PrecoVenda
        Else
            Dim vrTabelas As Variant
            vrTabelas = Split(cTabelaTerminal, ",")
            Dim cNomeTabela As String
            If UBound(vrTabelas) > 0 Then
               For i = 0 To UBound(vrTabelas)
                   If i = 0 Then
                      frmTerminalConsulta.txtPreco = RetornaPrecoVenda(pProduto.IG_ChaveUnica, CStr(vrTabelas(i)))
                   ElseIf i = 1 Then
                      frmTerminalConsulta.txtPreco2 = RetornaPrecoVenda(pProduto.IG_ChaveUnica, CStr(vrTabelas(i)))
                   End If
               Next
            End If
        End If
        
       Dim nEstoque As Currency
       nEstoque = dDao.GerarResultSet("select estoque from estoquefilial where codigoproduto =" & pProduto.IG_ChaveUnica).Fields("estoque").Value
            
       frmTerminalConsulta.txtEstoque = nEstoque
       
       If nEstoque <= 0 Then
          frmTerminalConsulta.frameEstoque.BackColor = vbRed
       Else
          frmTerminalConsulta.frameEstoque.BackColor = vbBlue
       End If
        
        If Val(Trim(CODFORN.Text)) <> 0 Then
              strSQL = "SELECT cadproduto.margemdelucro,cadproduto.ultimopreco,cadproduto.precodecompra, cadproduto.chaveunica AS CheveProd, cadproduto.loja AS LojaProd, cadproduto.Codigo AS codpord, cadproduto.nome, cadproduto.grupo, " & _
                       "cadproduto.subgrupo,cadproduto.foto, Fornecedores.idunico, Fornecedores.CODIGO AS CodFornc, Fornecedores.NOME AS nomeFornec " & _
                       "FROM cadproduto INNER JOIN forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo INNER JOIN " & _
                       "Fornecedores ON forneceproduto.codigoforn = Fornecedores.idunico " & _
                       "WHERE cadproduto.nome like '" & Text3 & "%' AND cadproduto.loja = " & RetornaCodigoLojaMatriz & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & IIf(Val(CODFORN) = 0, " ", " AND Fornecedores.CODIGO=" & CODFORN) & _
                       " ORDER BY nome"
        Else
              strSQL = "SELECT cadproduto.margemdelucro,cadproduto.ultimopreco,cadproduto.precodecompra, chaveunica AS CheveProd, loja AS LojaProd, Codigo AS codpord, nome, grupo, subgrupo, foto " & _
                       "FROM  cadproduto WHERE cadproduto.nome like '" & Text3 & "%' AND cadproduto.loja = " & RetornaCodigoLojaMatriz & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & _
                       " ORDER BY nome"
        End If
        data10.RecordSource = strSQL
        data10.Refresh
        If data10.Recordset.RecordCount <= 0 Then
            data10.RecordSource = "SELECT * FROM cadproduto WHERE codigo<0"
            data10.Refresh
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela,Itenstabelapreco.ultimamodificacao  FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & RetornaCodigoLojaMatriz & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
        Else
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela,Itenstabelapreco.ultimamodificacao  FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & RetornaCodigoLojaMatriz & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
        End If
        gradedeprodutos.Columns(0).Width = 800
        gradedeprodutos.Columns(1).Width = 800
        gradedeprodutos.Columns(2).Visible = False
        gradedeprodutos.Columns(3).Width = 1500
        gradedeprodutos.Columns(4).Width = 1500
        gradedeprodutos.Columns(5).Width = 1000
        gradedeprodutos.Columns(6).Width = 1000
        gradedeprodutos.Columns(7).Width = 1000
        gradedeprodutos.Columns(7).NumberFormat = "0.00 "
        gradedeprodutos.Columns(7).Alignment = dbgRight
        gradedeprodutos.Columns(8).Width = 700
        gradedeprodutos.Columns(9).Width = 1000
        gradedeprodutos.Refresh
        If Not cmdTerminal.Enabled Then
           Text3 = ""
           Text3.SetFocus
        End If
    Else
        frmTerminalConsulta.txtPreco = ""
        frmTerminalConsulta.txtProduto = "NÃO LOCALIZADO"
        
    End If
    Text3_GotFocus
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DKJGFKJ
If KeyCode = vbKeyDown Then

    DBGRID5.SetFocus
    SendKeys "{Home}"

End If
Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & RetornaCodigoLojaMatriz
      fornecedor.Refresh
      With fornecedor.Recordset
           If .RecordCount = 0 Then
              MsgBox "Fornecedor não encontrado", vbInformation, "Consulta aos Fornecedores"
              CODFORN = ""
           Else
              DataCombo2 = !nome
              codfornreal = !Idunico
              Command1.SetFocus
              
           End If
      End With
   Else
      DataCombo2.SetFocus
   End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODSUBGRUPO_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !ChaveUnica
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With

Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !ChaveUnica
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With
Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
        CODFORN.SetFocus
    Else
      With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !Codigo
                      CODFORN.SetFocus
                   End If
                End If
      End With
    End If
End If
Exit Sub
dfkjfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_LostFocus()
If Len(Trim(DataCombo1)) = 0 Then
    DataCombo1 = "TODOS"
    CODSUBGRUPO = 0
End If
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       DBGRID5.SetFocus
       SendKeys "{right}"
       Else
       fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME='" & DataCombo2 & "' AND LOJA=" & RetornaCodigoLojaMatriz
       fornecedor.Refresh
       With fornecedor.Recordset
            If .RecordCount = 0 Then
                MsgBox "Fornecedor não cadastrado", vbInformation, "Consulta aos Fornecedores"
                DataCombo2 = ""
            Else
                CODFORN = !Codigo
                codfornreal = !Idunico
                DBGRID5.SetFocus
                SendKeys "{right}"
            End If
       End With
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdkj
If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & RetornaCodigoLojaMatriz
   fornecedor.Refresh
   Exit Sub
End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_LostFocus()
If Len(Trim(DataCombo2)) = 0 Then
    DataCombo2 = "TODOS"
End If
End Sub

Private Sub grupoatual_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(grupoatual)) = 0 Or Trim(grupoatual) = "TODOS" Then
      grupoatual = "TODOS"
      CODGRUPO = 0
      CODSUBGRUPO.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("DESCRICAO='" & grupoatual & "'")
                If .EOF Then
                   MsgBox "Grupo não encontrado", vbInformation, "Consulta de Grupo"
                   grupoatual = ""
                Else
                   CODGRUPO = !Codigo
                   CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub


Private Sub CODSUBGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfgkjdf

If KeyAscii = 13 Then
   If Len(Trim(CODSUBGRUPO)) = 0 Or Val(CODSUBGRUPO) = 0 Then
      DataCombo1.SetFocus
   Else
      With subgrupo.Recordset
               If .RecordCount > 0 Then
                  .MoveFirst
                  .Find ("codigo='" & CODSUBGRUPO & "'")
                  If .EOF Then
                     MsgBox "Sub-Grupo não encontrado", vbInformation, "Consulta do Sub-Grupo"
                     CODSUBGRUPO = ""
                  Else
                    DataCombo1 = !descricao
                    CODFORN.SetFocus
                  End If
               End If
      End With
   End If
End If

Exit Sub
dkjfgkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   If Len(Trim(CODGRUPO)) = 0 Or Val(CODGRUPO) = 0 Then
       grupoatual.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODGRUPO) & "'")
                If .EOF Then
                    MsgBox "Grupo não cadastrado", vbInformation, "Consulta de Grupo"
                    CODGRUPO = ""
                Else
                    grupoatual = !descricao
                    CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub
Function DadosGeraisDoProduto(nCP_Chaveunica As Double, nIG_ChaveUnica As Double) As String
On Error GoTo DKJGFKJ
Dim cDadosProduto As String
Dim cDadosProduto2 As String
Dim cStringSQL As String
Dim rstTmp As New ADODB.Recordset

cStringSQL = "select  cp.codigo," & _
    "cp.nome,cp.ultimopreco custo,cp.precodecompra compra, cp.datacad datacadastro," & _
    "isnull(g.descricao,'') grupo," & _
    "isnull(g.codigo,'') codgrupo," & _
    "isnull(sg.descricao,'') subgrupo," & _
    "isnull(sg.codigo,'') codsubgrupo," & _
    "isnull(gra.descricao,'') grade," & _
    "isnull(gra.codigo,'') codgrade," & _
    "isnull(f.nome,'') fabricante, " & _
    "isnull(f.codigo,'') codfabricante " & _
    "from cadproduto cp " & _
        "left outer join grupo g " & _
            "on g.codigo=cp.grupo and g.loja=cp.loja " & _
        "left outer join subgrupo sg " & _
            "on sg.chaveunica = cp.idsubgrupo " & _
        "left outer join grade gra " & _
            "on cast(gra.CODIGO as varchar)=cp.codgrade and cp.loja=gra.loja " & _
        "left outer join fabricante f " & _
            "on f.codigo=cp.fabricante " & _
            "where cp.chaveunica = " & nCP_Chaveunica
            
cDadosProduto = ""
Set rstTmp = dDao.GerarResultSet(cStringSQL)
With rstTmp
     cDadosProduto = .Fields("Codigo").Value & " - " & .Fields("Nome").Value & vbCrLf & _
                      IIf(Not IsNull(.Fields("datacadastro").Value), "Data Cadastro : " & .Fields("datacadastro").Value & vbCrLf, "") & _
                      IIf(Len(Trim(.Fields("grupo").Value)) > 0, "Grupo         : (" & .Fields("codgrupo").Value & ")" & .Fields("grupo").Value & vbCrLf, "") & _
                      IIf(Len(Trim(.Fields("subgrupo").Value)) > 9, "SubGrupo      : (" & .Fields("codsubgrupo").Value & ")" & .Fields("subgrupo").Value & vbCrLf, "") & _
                      IIf(Len(Trim(.Fields("grade").Value)) > 0, "Grade         : (" & .Fields("codgrade").Value & ")" & .Fields("grade").Value & vbCrLf, "") & _
                      IIf(Len(Trim(.Fields("fabricante").Value)) > 0, "Fabricante    : (" & .Fields("codfabricante").Value & ")" & .Fields("fabricante").Value & vbCrLf, "")
                      
                      
End With


cStringSQL = "select f.codigo,f.nome from fornecedores f inner join forneceproduto fp on fp.codigoforn=f.idunico where fp.codigo=" & nCP_Chaveunica
Set rstTmp = dDao.GerarResultSet(cStringSQL)
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        cDadosProduto2 = "Fornecedor(es)" & vbCrLf
        While Not .EOF
                cDadosProduto2 = cDadosProduto2 & "(" & .Fields("codigo").Value & ") " & .Fields("Nome").Value & vbCrLf
                .MoveNext
        Wend
     End If
End With

Set dbgEstoque.DataSource = dDao.GerarResultSet("select f.NomeFilial , ef.Estoque from Filial f inner join EstoqueFilial ef on ef.codigofilial = f.codigofilial where ef.codigoproduto=" & nIG_ChaveUnica)

DadosGeraisDoProduto = cDadosProduto & cDadosProduto2

Exit Function
DKJGFKJ:
MsgBox Err.Description


End Function

Function InicializarCB_Tabelas() As Boolean
On Error GoTo fjdfkdk

Set dcTabelas.RowSource = dDao.GerarResultSet("select codigo,descricao from tabeladepreco where loja=" & RetornaCodigoLojaMatriz)
dcTabelas.ListField = "descricao"
dcTabelas.BoundColumn = "codigo"


InicializarCB_Tabelas = True
Exit Function
fjdfkdk:
MsgBox Err.Description
End Function

Function AtualizarPreco(nTabelaDePreco As Integer, nIGChaveUnica As Double, nPrecoCusto As Currency, nPrecoCompra As Currency, nLucro As Currency, nPrecoFinal As Currency) As Boolean
On Error GoTo fjdfkdk

dDao.IniciarTransaction

If AtualizarPreco_Acao(nTabelaDePreco, nIGChaveUnica, nPrecoCusto, nPrecoCompra, nLucro, nPrecoFinal) Then
    dDao.GravarTransacao
    AtualizarPreco = True
Else
    dDao.DefazerTransacao
End If


Exit Function
fjdfkdk:
MsgBox Err.Description

End Function
Function AtualizarPreco_Acao(nTabelaDePreco As Integer, nIGChaveUnica As Double, nPrecoCusto As Currency, nPrecoCompra As Currency, nLucro As Currency, nPrecoFinal As Currency) As Boolean
On Error GoTo fjdfkdk

If Not dDao.ExecutaSQL("update cadproduto set precodecompra=" & FormatarNumeroQuery(nPrecoCompra) & ", ultimopreco=" & FormatarNumeroQuery(nPrecoCusto) & ",margemdelucro=" & FormatarNumeroQuery(nLucro) & " from cadproduto, itensgradeproduto where cadproduto.chaveunica=itensgradeproduto.codigo and itensgradeproduto.chaveunica=" & nIGChaveUnica) Then Exit Function

If Not dDao.ExecutaSQL("update itenstabelapreco set precovenda = " & FormatarNumeroQuery(nPrecoFinal) & " from itenstabelapreco,tabeladepreco where tabeladepreco.chaveunica=itenstabelapreco.codigo and itenstabelapreco.codigoproduto=" & nIGChaveUnica & " and tabeladepreco.codigo=" & nTabelaDePreco) Then Exit Function

AtualizarPreco_Acao = True
Exit Function
fjdfkdk:
MsgBox Err.Description

End Function

Private Sub Text3_LostFocus()
If Not cmdTerminal.Enabled Then
    Text3.SetFocus
End If
End Sub
