VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "dblist32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form CadastroProdutos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Produtos"
   ClientHeight    =   9060
   ClientLeft      =   1920
   ClientTop       =   1950
   ClientWidth     =   11865
   Icon            =   "CadastroProdutos.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9060
   ScaleWidth      =   11865
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame8 
      Height          =   495
      Left            =   9645
      TabIndex        =   150
      Top             =   2595
      Width           =   2070
      Begin VB.CommandButton btNavegacao 
         Caption         =   ">"
         Height          =   285
         Index           =   2
         Left            =   1060
         TabIndex        =   154
         ToolTipText     =   "Registro Próximo"
         Top             =   150
         Width           =   420
      End
      Begin VB.CommandButton btNavegacao 
         Caption         =   "<"
         Height          =   285
         Index           =   1
         Left            =   590
         TabIndex        =   153
         ToolTipText     =   "Registro Anterior"
         Top             =   150
         Width           =   420
      End
      Begin VB.CommandButton btNavegacao 
         Caption         =   ">>"
         Height          =   285
         Index           =   3
         Left            =   1530
         TabIndex        =   152
         ToolTipText     =   "Último Registro"
         Top             =   150
         Width           =   420
      End
      Begin VB.CommandButton btNavegacao 
         Caption         =   "<<"
         Height          =   285
         Index           =   0
         Left            =   120
         TabIndex        =   151
         ToolTipText     =   "Primeiro Registro"
         Top             =   150
         Width           =   420
      End
   End
   Begin VB.CommandButton Command18 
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
      Left            =   6840
      Style           =   1  'Graphical
      TabIndex        =   53
      Top             =   8385
      Width           =   1335
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Movimentação de Estoque - F11"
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
      Left            =   8280
      Style           =   1  'Graphical
      TabIndex        =   54
      Top             =   8385
      Width           =   1360
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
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
      Left            =   600
      Picture         =   "CadastroProdutos.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   50
      Top             =   8130
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "Gra&var - F3"
      Height          =   765
      Left            =   1935
      Picture         =   "CadastroProdutos.frx":2A19
      Style           =   1  'Graphical
      TabIndex        =   51
      Top             =   8130
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   3270
      Picture         =   "CadastroProdutos.frx":348D
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   8130
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   10080
      Picture         =   "CadastroProdutos.frx":4103
      Style           =   1  'Graphical
      TabIndex        =   55
      Top             =   8130
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadastroProdutos.frx":4D05
      Height          =   2190
      Left            =   150
      TabIndex        =   85
      Top             =   435
      Width           =   7650
      _ExtentX        =   13494
      _ExtentY        =   3863
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14810879
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Código"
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
         Caption         =   "Descricao"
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
         DataField       =   "unidade"
         Caption         =   "Unid.Venda"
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
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5474,835
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   929,764
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtprod1 
      Height          =   390
      Left            =   0
      Top             =   1680
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   688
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
      RecordSource    =   "select * from cadproduto where codigo=null order by codigo"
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
   Begin VB.Frame Frame4 
      Caption         =   "Procurar (F12)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2595
      Left            =   7830
      TabIndex        =   74
      Top             =   10
      Width           =   3915
      Begin VB.TextBox Text9 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1395
         TabIndex        =   158
         Top             =   2055
         Width           =   2400
      End
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1395
         TabIndex        =   149
         Top             =   240
         Width           =   2400
      End
      Begin VB.TextBox Text7 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1395
         TabIndex        =   59
         Top             =   1670
         Width           =   2400
      End
      Begin VB.TextBox Text6 
         CausesValidation=   0   'False
         Height          =   345
         HideSelection   =   0   'False
         Left            =   1395
         TabIndex        =   58
         Top             =   950
         Width           =   2400
      End
      Begin VB.TextBox Text5 
         CausesValidation=   0   'False
         Height          =   345
         HideSelection   =   0   'False
         Left            =   1395
         TabIndex        =   57
         Top             =   595
         Width           =   2400
      End
      Begin VB.TextBox Nome 
         CausesValidation=   0   'False
         Height          =   345
         HideSelection   =   0   'False
         Left            =   1395
         TabIndex        =   56
         Top             =   1305
         Width           =   2400
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Ref Adicionais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   43
         Left            =   75
         TabIndex        =   159
         Top             =   2100
         Width           =   1305
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Descricao:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   26
         Left            =   75
         TabIndex        =   93
         Top             =   1710
         Width           =   930
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Referencia:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   25
         Left            =   75
         TabIndex        =   89
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cod.Barra Int"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   24
         Left            =   75
         TabIndex        =   88
         Top             =   645
         Width           =   1140
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cod.Barra Forn"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   23
         Left            =   75
         TabIndex        =   87
         Top             =   285
         Width           =   1290
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Codigo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   22
         Left            =   75
         TabIndex        =   86
         Top             =   1350
         Width           =   660
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4815
      Left            =   75
      TabIndex        =   0
      Top             =   3150
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   8493
      _Version        =   393216
      Tabs            =   6
      Tab             =   4
      TabsPerRow      =   6
      TabHeight       =   520
      BackColor       =   14150640
      TabCaption(0)   =   "&Geral"
      TabPicture(0)   =   "CadastroProdutos.frx":4D1B
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "lblLabels(0)"
      Tab(0).Control(1)=   "lblLabels(1)"
      Tab(0).Control(2)=   "lblLabels(2)"
      Tab(0).Control(3)=   "lblLabels(3)"
      Tab(0).Control(4)=   "lblLabels(28)"
      Tab(0).Control(5)=   "Frame6"
      Tab(0).Control(6)=   "Frame5"
      Tab(0).Control(7)=   "Frame3"
      Tab(0).Control(8)=   "MaskEdBox1"
      Tab(0).Control(9)=   "TXTFIELDS(0)"
      Tab(0).Control(10)=   "TXTFIELDS(1)"
      Tab(0).Control(11)=   "TXTFIELDS(2)"
      Tab(0).Control(12)=   "Frame2"
      Tab(0).Control(13)=   "TXTFIELDS(4)"
      Tab(0).ControlCount=   14
      TabCaption(1)   =   "F&oto/Promocional"
      TabPicture(1)   =   "CadastroProdutos.frx":4D37
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblLabels(36)"
      Tab(1).Control(1)=   "cbEscolherFoto"
      Tab(1).Control(2)=   "cdlimagem"
      Tab(1).Control(3)=   "picimagem"
      Tab(1).Control(4)=   "btLimpar"
      Tab(1).Control(5)=   "Frame7"
      Tab(1).ControlCount=   6
      TabCaption(2)   =   "&Fiscal"
      TabPicture(2)   =   "CadastroProdutos.frx":4D53
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "lblLabels(11)"
      Tab(2).Control(1)=   "lblLabels(15)"
      Tab(2).Control(2)=   "lblLabels(16)"
      Tab(2).Control(3)=   "lblLabels(17)"
      Tab(2).Control(4)=   "lblLabels(18)"
      Tab(2).Control(5)=   "lblLabels(19)"
      Tab(2).Control(6)=   "lblLabels(20)"
      Tab(2).Control(7)=   "Frame(0)"
      Tab(2).Control(8)=   "Frame(1)"
      Tab(2).Control(9)=   "nbn"
      Tab(2).Control(10)=   "pipi"
      Tab(2).Control(11)=   "Command3"
      Tab(2).Control(12)=   "Combo1"
      Tab(2).Control(13)=   "DBCombo4"
      Tab(2).Control(14)=   "Command4"
      Tab(2).Control(15)=   "Command5"
      Tab(2).Control(16)=   "Text3"
      Tab(2).Control(17)=   "dbcombo7"
      Tab(2).Control(18)=   "tabaliquotas"
      Tab(2).Control(19)=   "dtNatureza"
      Tab(2).Control(20)=   "dbcombo6"
      Tab(2).Control(21)=   "dbcombo5"
      Tab(2).ControlCount=   22
      TabCaption(3)   =   "G&rade"
      TabPicture(3)   =   "CadastroProdutos.frx":4D6F
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Label11"
      Tab(3).Control(1)=   "Label14"
      Tab(3).Control(2)=   "Label15"
      Tab(3).Control(3)=   "Label16"
      Tab(3).Control(4)=   "nometabelapadrao"
      Tab(3).Control(5)=   "itensmovest"
      Tab(3).Control(6)=   "dadosmovest"
      Tab(3).Control(7)=   "Command6"
      Tab(3).Control(8)=   "Command8"
      Tab(3).Control(9)=   "Command9"
      Tab(3).Control(10)=   "Command12"
      Tab(3).Control(11)=   "Command13"
      Tab(3).Control(12)=   "tabeladegrades"
      Tab(3).Control(13)=   "gradedeprodutos"
      Tab(3).Control(14)=   "codigotabelapadrao"
      Tab(3).Control(15)=   "txCodBalanca"
      Tab(3).Control(16)=   "btGeraCodBalanca"
      Tab(3).Control(17)=   "Text8"
      Tab(3).Control(18)=   "Command14"
      Tab(3).ControlCount=   19
      TabCaption(4)   =   "&Preços"
      TabPicture(4)   =   "CadastroProdutos.frx":4D8B
      Tab(4).ControlEnabled=   -1  'True
      Tab(4).Control(0)=   "Label13"
      Tab(4).Control(0).Enabled=   0   'False
      Tab(4).Control(1)=   "Command16"
      Tab(4).Control(1).Enabled=   0   'False
      Tab(4).Control(2)=   "DataGrid3"
      Tab(4).Control(2).Enabled=   0   'False
      Tab(4).Control(3)=   "Frame9"
      Tab(4).Control(3).Enabled=   0   'False
      Tab(4).Control(4)=   "Frame10"
      Tab(4).Control(4).Enabled=   0   'False
      Tab(4).ControlCount=   5
      TabCaption(5)   =   "F&ornecedores"
      TabPicture(5)   =   "CadastroProdutos.frx":4DA7
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Label12"
      Tab(5).Control(1)=   "data2"
      Tab(5).Control(2)=   "DataGrid2"
      Tab(5).Control(3)=   "Command15"
      Tab(5).Control(4)=   "Command11"
      Tab(5).Control(5)=   "Command10"
      Tab(5).ControlCount=   6
      Begin VB.Frame Frame10 
         Caption         =   "Atualizar Preço das Tabela Dependentes de Percentual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   690
         Left            =   5520
         TabIndex        =   162
         Top             =   3870
         Width           =   4950
         Begin VB.CheckBox ckTabelaDependentes 
            Caption         =   "Ativado"
            Height          =   255
            Left            =   1875
            TabIndex        =   163
            Top             =   270
            Width           =   1095
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Repetir Preço nos Itens da Mesma Tabela"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   690
         Left            =   1695
         TabIndex        =   160
         Top             =   3855
         Width           =   3735
         Begin VB.CheckBox ckRepetir 
            Caption         =   "Ativado"
            Height          =   255
            Left            =   1140
            TabIndex        =   161
            Top             =   300
            Width           =   945
         End
      End
      Begin VB.CommandButton Command14 
         Caption         =   "&Referências Adic."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   -65985
         TabIndex        =   156
         Top             =   4258
         Width           =   1755
      End
      Begin VB.TextBox Text8 
         Alignment       =   1  'Right Justify
         DataField       =   "NomeBalanca"
         DataSource      =   "dtprod1"
         Height          =   330
         Left            =   -69240
         MaxLength       =   20
         TabIndex        =   148
         Top             =   660
         Width           =   3015
      End
      Begin VB.CommandButton btGeraCodBalanca 
         Caption         =   "&Gerar Código"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   310
         Left            =   -64920
         TabIndex        =   146
         Top             =   690
         Width           =   1335
      End
      Begin VB.TextBox txCodBalanca 
         Alignment       =   1  'Right Justify
         DataField       =   "REF"
         DataSource      =   "dtprod1"
         Height          =   330
         Left            =   -66120
         MaxLength       =   6
         TabIndex        =   145
         Top             =   660
         Width           =   1215
      End
      Begin MSDataGridLib.DataGrid DataGrid3 
         Bindings        =   "CadastroProdutos.frx":4DC3
         Height          =   2670
         Left            =   1695
         TabIndex        =   102
         Top             =   1170
         Width           =   8760
         _ExtentX        =   15452
         _ExtentY        =   4710
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14810879
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
            DataField       =   "Cor"
            Caption         =   "Cor"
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
            DataField       =   "Codbarraint"
            Caption         =   "Cod.Barra Int."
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
            DataField       =   "tabela"
            Caption         =   "Tabela"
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
            DataField       =   "preco"
            Caption         =   "Preço"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "###,##0.00"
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
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   2009,764
            EndProperty
            BeginProperty Column02 
               Locked          =   -1  'True
               ColumnWidth     =   3000,189
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1275,024
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame7 
         Height          =   2175
         Left            =   -69000
         TabIndex        =   132
         Top             =   360
         Width           =   5535
         Begin VB.CheckBox Check5 
            CausesValidation=   0   'False
            DataField       =   "PermitirDesconto"
            DataSource      =   "dtprod1"
            Height          =   285
            Left            =   3360
            TabIndex        =   134
            Top             =   600
            Width           =   195
         End
         Begin MSMask.MaskEdBox MaskEdBox5 
            DataField       =   "DescPermitido"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   2880
            TabIndex        =   135
            Top             =   1080
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox6 
            DataField       =   "DescPermitidoDe"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   1875
            TabIndex        =   136
            Top             =   1605
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox7 
            DataField       =   "DescPermitidoA"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   3765
            TabIndex        =   137
            Top             =   1605
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "% Desconto Permitido"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   13
            Left            =   120
            TabIndex        =   141
            Top             =   1080
            Width           =   2310
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Vigorando De:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   38
            Left            =   120
            TabIndex        =   140
            Top             =   1635
            Width           =   1515
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Utilizar Desconto Promocional"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   39
            Left            =   120
            TabIndex        =   139
            Top             =   600
            Width           =   3150
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "À"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   40
            Left            =   3360
            TabIndex        =   138
            Top             =   1635
            Width           =   165
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Promocional"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   35
            Left            =   45
            TabIndex        =   133
            Top             =   120
            Width           =   5640
         End
      End
      Begin VB.TextBox TXTFIELDS 
         CausesValidation=   0   'False
         DataField       =   "NOMEIMPRESSO"
         DataSource      =   "dtprod1"
         Height          =   285
         Index           =   4
         Left            =   -71400
         MaxLength       =   100
         TabIndex        =   3
         Top             =   795
         Width           =   5490
      End
      Begin VB.Frame Frame2 
         Height          =   800
         Left            =   -74880
         TabIndex        =   109
         Top             =   1080
         Width           =   11500
         Begin MSMask.MaskEdBox MaskEdBox4 
            DataField       =   "ultimopreco"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   7560
            TabIndex        =   8
            Top             =   420
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            _Version        =   393216
            Format          =   "R$#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox2 
            DataField       =   "comissaoadicional"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   5400
            TabIndex        =   7
            Top             =   420
            Width           =   630
            _ExtentX        =   1111
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox3 
            DataField       =   "margemdelucro"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   2595
            TabIndex        =   6
            Top             =   420
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox8 
            DataField       =   "Precodecompra"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   10320
            TabIndex        =   9
            Top             =   420
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            _Version        =   393216
            Format          =   "R$#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "% Comissão Adicional"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   12
            Left            =   3285
            TabIndex        =   114
            Top             =   450
            Width           =   2085
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "% Margem de Lucro Ideal"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   14
            Left            =   45
            TabIndex        =   113
            Top             =   450
            Width           =   2430
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Preço de Custo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   21
            Left            =   6120
            TabIndex        =   112
            Top             =   450
            Width           =   1440
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Preço de Compra"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   41
            Left            =   8520
            TabIndex        =   111
            Top             =   450
            Width           =   1665
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Política de Venda"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   34
            Left            =   45
            TabIndex        =   110
            Top             =   120
            Width           =   11400
         End
      End
      Begin VB.CommandButton btLimpar 
         Caption         =   "&Limpar"
         Height          =   390
         Left            =   -72960
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   4290
         Width           =   1785
      End
      Begin VB.PictureBox picimagem 
         DataField       =   "FOTO"
         DataSource      =   "dtprod1"
         Height          =   3495
         Left            =   -74880
         ScaleHeight     =   3435
         ScaleWidth      =   5475
         TabIndex        =   107
         Top             =   720
         Width           =   5535
      End
      Begin MSComDlg.CommonDialog cdlimagem 
         Left            =   -70200
         Top             =   4080
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.CommandButton Command10 
         Caption         =   "Selecionar"
         Height          =   315
         Left            =   -72105
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   3285
         Width           =   1560
      End
      Begin VB.CommandButton Command11 
         Caption         =   "Cadastra"
         Height          =   315
         Left            =   -70545
         Style           =   1  'Graphical
         TabIndex        =   48
         Top             =   3285
         Width           =   1665
      End
      Begin VB.CommandButton Command15 
         Caption         =   "Remover"
         Height          =   315
         Left            =   -67725
         Style           =   1  'Graphical
         TabIndex        =   49
         Top             =   3270
         Width           =   1560
      End
      Begin VB.TextBox codigotabelapadrao 
         Height          =   330
         Left            =   -63840
         TabIndex        =   98
         Top             =   720
         Visible         =   0   'False
         Width           =   195
      End
      Begin MSAdodcLib.Adodc ITENSGRADES 
         Height          =   330
         Left            =   -66645
         Top             =   2820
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
         Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=principal;Data Source=MATRIZ"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=principal;Data Source=MATRIZ"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM ITENSTABGRADE where codigo=null"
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
      Begin MSDataListLib.DataCombo dbcombo5 
         Bindings        =   "CadastroProdutos.frx":4DDD
         DataField       =   "naturezaoperação"
         DataSource      =   "dtprod1"
         Height          =   315
         Left            =   -71280
         TabIndex        =   94
         Top             =   3443
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   "DataCombo1"
      End
      Begin MSDataListLib.DataCombo dbcombo6 
         Bindings        =   "CadastroProdutos.frx":4DF6
         DataField       =   "codnatureza"
         DataSource      =   "dtprod1"
         Height          =   315
         Left            =   -72330
         TabIndex        =   31
         Top             =   3450
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Codigo"
         Text            =   "DataCombo1"
      End
      Begin MSAdodcLib.Adodc dtNatureza 
         Height          =   330
         Left            =   -65880
         Top             =   4200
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
         RecordSource    =   "select * from natureza"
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
      Begin MSAdodcLib.Adodc tabaliquotas 
         Height          =   330
         Left            =   -64680
         Top             =   4200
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
         RecordSource    =   "select * from aliquotas"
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
      Begin MSDataListLib.DataCombo dbcombo7 
         Bindings        =   "CadastroProdutos.frx":4E0F
         DataField       =   "Percentualdeicms"
         DataSource      =   "dtprod1"
         Height          =   315
         Left            =   -65760
         TabIndex        =   33
         Top             =   1523
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "icms"
         Text            =   "DataCombo1"
      End
      Begin MSDataGridLib.DataGrid gradedeprodutos 
         Bindings        =   "CadastroProdutos.frx":4E2A
         Height          =   2940
         Left            =   -74880
         TabIndex        =   41
         Top             =   1080
         Width           =   11325
         _ExtentX        =   19976
         _ExtentY        =   5186
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   14810879
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         AllowAddNew     =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         ColumnCount     =   8
         BeginProperty Column00 
            DataField       =   "cor"
            Caption         =   "Cor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "#.##0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "tamanho"
            Caption         =   "Tamanho"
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
            DataField       =   "codbarraint"
            Caption         =   "Cod.Barra Int"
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
            DataField       =   "codbarraforn"
            Caption         =   "Cod.Barra Forn."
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
         BeginProperty Column04 
            DataField       =   "precocompra"
            Caption         =   "Preço/Compra"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#####.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "precovenda"
            Caption         =   "Preço/Venda"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#####.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "estoqueinicial"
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
         BeginProperty Column07 
            DataField       =   "referencia"
            Caption         =   "Referência"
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
               ColumnWidth     =   2819,906
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1830,047
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1830,047
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1154,835
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   2099,906
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc tabeladegrades 
         Height          =   330
         Left            =   -67545
         Top             =   2340
         Width           =   2310
         _ExtentX        =   4075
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
         RecordSource    =   "select * from itensgradeproduto WHERE CODIGO=NULL"
         Caption         =   "grade do produto"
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
      Begin VB.TextBox Text3 
         DataField       =   "Codaliquota"
         DataSource      =   "dtprod1"
         Height          =   300
         Left            =   -65760
         TabIndex        =   32
         Text            =   "Text3"
         Top             =   1050
         Width           =   315
      End
      Begin VB.CommandButton Command13 
         Caption         =   "&Confirma  (F5)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   -74280
         TabIndex        =   42
         Top             =   4258
         Width           =   1635
      End
      Begin VB.CommandButton Command12 
         Caption         =   "&Tamanho  (F6)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   -72645
         TabIndex        =   43
         Top             =   4258
         Width           =   1635
      End
      Begin VB.CommandButton Command9 
         Caption         =   "Apaga Gra&de (F9)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   -67740
         TabIndex        =   46
         Top             =   4258
         Width           =   1755
      End
      Begin VB.CommandButton Command8 
         Caption         =   "Apaga Ite&m (F8)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   -69375
         TabIndex        =   45
         Top             =   4258
         Width           =   1635
      End
      Begin VB.CommandButton Command6 
         Caption         =   "  Core&s   (F7)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   -71010
         TabIndex        =   44
         Top             =   4258
         Width           =   1635
      End
      Begin VB.CommandButton Command5 
         Caption         =   "+"
         Height          =   300
         Left            =   -68595
         TabIndex        =   73
         Top             =   3450
         Width           =   285
      End
      Begin VB.CommandButton Command4 
         Caption         =   "+"
         Height          =   300
         Left            =   -64215
         TabIndex        =   36
         Top             =   2010
         Width           =   285
      End
      Begin MSDBCtls.DBCombo DBCombo4 
         Bindings        =   "CadastroProdutos.frx":4E47
         DataField       =   "Classificaçãofiscal"
         DataSource      =   "dtprod1"
         Height          =   315
         Left            =   -65760
         TabIndex        =   35
         Top             =   2003
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Codigo"
         Text            =   ""
      End
      Begin VB.ComboBox Combo1 
         DataField       =   "Origemdoproduto"
         DataSource      =   "dtprod1"
         Height          =   315
         ItemData        =   "CadastroProdutos.frx":4E64
         Left            =   -65760
         List            =   "CadastroProdutos.frx":4E71
         TabIndex        =   39
         Top             =   3443
         Width           =   2220
      End
      Begin VB.CommandButton Command3 
         Caption         =   "+"
         Height          =   300
         Left            =   -64560
         TabIndex        =   34
         Top             =   1530
         Width           =   315
      End
      Begin VB.TextBox pipi 
         DataField       =   "Percentualipi"
         DataSource      =   "dtprod1"
         Height          =   300
         Left            =   -65760
         TabIndex        =   38
         Top             =   2970
         Width           =   810
      End
      Begin VB.TextBox nbn 
         DataField       =   "Codigonbn"
         DataSource      =   "dtprod1"
         Height          =   300
         Left            =   -65760
         TabIndex        =   37
         Top             =   2490
         Width           =   1290
      End
      Begin VB.Frame Frame 
         Caption         =   "Tributação do IPI"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1815
         Index           =   1
         Left            =   -74760
         TabIndex        =   65
         Top             =   960
         Width           =   3285
         Begin VB.TextBox Text1 
            DataField       =   "Tributaçãoipi"
            DataSource      =   "dtprod1"
            Height          =   360
            Left            =   360
            MaxLength       =   1
            TabIndex        =   29
            Top             =   765
            Width           =   660
         End
         Begin VB.Label Label3 
            Caption         =   "3 - Outras"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1395
            TabIndex        =   79
            Top             =   1335
            Width           =   1410
         End
         Begin VB.Label Label2 
            Caption         =   "2 - Tributado"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1380
            TabIndex        =   77
            Top             =   840
            Width           =   1260
         End
         Begin VB.Label Label1 
            Caption         =   "1 - Isento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1395
            TabIndex        =   75
            Top             =   330
            Width           =   1365
         End
      End
      Begin VB.Frame Frame 
         Caption         =   "Tributação do ICMS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2025
         Index           =   0
         Left            =   -71340
         TabIndex        =   64
         Top             =   960
         Width           =   3105
         Begin VB.TextBox Text2 
            DataField       =   "Tributaçãoicms"
            DataSource      =   "dtprod1"
            Height          =   360
            Left            =   195
            MaxLength       =   1
            TabIndex        =   30
            Text            =   "Text1"
            Top             =   810
            Width           =   345
         End
         Begin VB.Label Label8 
            Caption         =   "3 - Não Incidencia"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   735
            TabIndex        =   84
            Top             =   1110
            Width           =   1650
         End
         Begin VB.Label Label7 
            Caption         =   "4 - Substiruição Tributária"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   750
            TabIndex        =   83
            Top             =   1515
            Width           =   2235
         End
         Begin VB.Label Label6 
            Caption         =   "2 - Isento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   750
            TabIndex        =   82
            Top             =   780
            Width           =   1260
         End
         Begin VB.Label Label5 
            Caption         =   "1 - Tributado"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   750
            TabIndex        =   81
            Top             =   420
            Width           =   1350
         End
      End
      Begin VB.CommandButton cbEscolherFoto 
         Caption         =   "&Escolher Foto"
         Height          =   390
         Left            =   -74880
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   4290
         Width           =   1785
      End
      Begin VB.TextBox TXTFIELDS 
         CausesValidation=   0   'False
         DataField       =   "unidade"
         DataSource      =   "dtprod1"
         Height          =   285
         Index           =   2
         Left            =   -64680
         TabIndex        =   4
         Top             =   465
         Width           =   495
      End
      Begin VB.TextBox TXTFIELDS 
         CausesValidation=   0   'False
         DataField       =   "nome"
         DataSource      =   "dtprod1"
         Height          =   285
         Index           =   1
         Left            =   -71400
         MaxLength       =   100
         TabIndex        =   2
         Top             =   480
         Width           =   5490
      End
      Begin VB.TextBox TXTFIELDS 
         BackColor       =   &H00FFFFFF&
         CausesValidation=   0   'False
         DataField       =   "codigo"
         DataSource      =   "dtprod1"
         Height          =   310
         Index           =   0
         Left            =   -74880
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   725
         Width           =   960
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         CausesValidation=   0   'False
         DataField       =   "datacad"
         DataSource      =   "dtprod1"
         Height          =   285
         Left            =   -64680
         TabIndex        =   5
         Top             =   795
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "dd-mm-yyyy"
         PromptChar      =   "_"
      End
      Begin MSAdodcLib.Adodc dadosmovest 
         Height          =   540
         Left            =   -74070
         Top             =   1830
         Visible         =   0   'False
         Width           =   1965
         _ExtentX        =   3466
         _ExtentY        =   953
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
         RecordSource    =   "select * from dadosmoviestoque WHERE CODIGO = NULL order by codigo"
         Caption         =   "dadosMov"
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
      Begin MSAdodcLib.Adodc itensmovest 
         Height          =   540
         Left            =   -72030
         Top             =   1830
         Visible         =   0   'False
         Width           =   1965
         _ExtentX        =   3466
         _ExtentY        =   953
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
         RecordSource    =   "select * from itensmovestoque where codigo=null"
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
      Begin MSDataListLib.DataCombo nometabelapadrao 
         Bindings        =   "CadastroProdutos.frx":4EC3
         Height          =   330
         Left            =   -74880
         TabIndex        =   40
         Top             =   660
         Width           =   2685
         _ExtentX        =   4736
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
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "CadastroProdutos.frx":4EDD
         Height          =   2040
         Left            =   -72090
         TabIndex        =   104
         Top             =   1200
         Width           =   5910
         _ExtentX        =   10425
         _ExtentY        =   3598
         _Version        =   393216
         BackColor       =   14810879
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         AllowAddNew     =   -1  'True
         AllowDelete     =   -1  'True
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
         ColumnCount     =   1
         BeginProperty Column00 
            DataField       =   "fornecedor"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   4830,236
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc data2 
         Height          =   330
         Left            =   -64800
         Top             =   3720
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
         RecordSource    =   "select * from forneceproduto WHERE CODIGO = NULL"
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
      Begin VB.Frame Frame3 
         Height          =   2775
         Left            =   -74880
         TabIndex        =   115
         Top             =   1920
         Width           =   2655
         Begin VB.TextBox TXTFIELDS 
            Alignment       =   1  'Right Justify
            CausesValidation=   0   'False
            DataField       =   "Localizacao"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   11
            Left            =   1485
            TabIndex        =   15
            Top             =   2400
            Width           =   990
         End
         Begin VB.TextBox TXTFIELDS 
            Alignment       =   1  'Right Justify
            CausesValidation=   0   'False
            DataField       =   "Validade"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   9
            Left            =   1890
            TabIndex        =   13
            Top             =   1680
            Width           =   600
         End
         Begin VB.CheckBox Check4 
            CausesValidation=   0   'False
            DataField       =   "bloqueado"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   2235
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   14
            Top             =   2040
            Width           =   240
         End
         Begin VB.CheckBox Check3 
            CausesValidation=   0   'False
            DataField       =   "francionado"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   2250
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   12
            Top             =   1275
            Width           =   240
         End
         Begin VB.CheckBox Check1 
            CausesValidation=   0   'False
            DataField       =   "Grade"
            DataSource      =   "dtprod1"
            Height          =   285
            Left            =   2250
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   10
            Top             =   480
            Width           =   195
         End
         Begin VB.CheckBox Check2 
            CausesValidation=   0   'False
            DataField       =   "cor"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   2250
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   11
            Top             =   885
            Width           =   270
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Localização"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   44
            Left            =   90
            TabIndex        =   155
            Top             =   2460
            Width           =   1155
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Validade (Dias)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   37
            Left            =   120
            TabIndex        =   143
            Top             =   1680
            Width           =   1440
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Bloquear Produto:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   27
            Left            =   105
            TabIndex        =   120
            Top             =   2040
            Width           =   1740
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtd. Fracionada"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   7
            Left            =   135
            TabIndex        =   119
            Top             =   1275
            Width           =   1530
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Produto c/ Grade"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   5
            Left            =   150
            TabIndex        =   118
            Top             =   480
            Width           =   1620
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Utiliza Cor:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   6
            Left            =   135
            TabIndex        =   117
            Top             =   885
            Width           =   1050
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Opções do Produtos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   32
            Left            =   45
            TabIndex        =   116
            Top             =   120
            Width           =   2550
         End
      End
      Begin VB.Frame Frame5 
         Height          =   2775
         Left            =   -72120
         TabIndex        =   121
         Top             =   1920
         Width           =   2295
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "EstoqueIdeal"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   7
            Left            =   1080
            TabIndex        =   17
            Top             =   1418
            Width           =   840
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "minimo"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   3
            Left            =   1080
            TabIndex        =   16
            Top             =   600
            Width           =   840
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "maximo"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   5
            Left            =   1080
            TabIndex        =   18
            Top             =   2258
            Width           =   840
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ideal"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   42
            Left            =   240
            TabIndex        =   125
            Top             =   1440
            Width           =   480
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Mínimo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   8
            Left            =   240
            TabIndex        =   124
            Top             =   600
            Width           =   705
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Máximo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   29
            Left            =   240
            TabIndex        =   123
            Top             =   2280
            Width           =   765
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Limites do Estoque"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   31
            Left            =   45
            TabIndex        =   122
            Top             =   120
            Width           =   2190
         End
      End
      Begin VB.Frame Frame6 
         Height          =   2775
         Left            =   -69755
         TabIndex        =   126
         Top             =   1920
         Width           =   6375
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "grupo"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   8
            Left            =   240
            TabIndex        =   19
            Top             =   615
            Width           =   675
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "subgrupo"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   10
            Left            =   240
            TabIndex        =   21
            Top             =   1185
            Width           =   675
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "codgrade"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   12
            Left            =   240
            TabIndex        =   25
            Top             =   2385
            Width           =   675
         End
         Begin VB.CommandButton Command1 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   310
            Left            =   5640
            TabIndex        =   76
            Top             =   600
            Width           =   615
         End
         Begin VB.CommandButton Command2 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   310
            Left            =   5640
            TabIndex        =   80
            Top             =   2385
            Width           =   615
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "FABRICANTE"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   6
            Left            =   240
            TabIndex        =   23
            Top             =   1800
            Width           =   675
         End
         Begin VB.CommandButton Command17 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   310
            Left            =   5640
            TabIndex        =   78
            Top             =   1800
            Width           =   615
         End
         Begin MSDataListLib.DataCombo dbcombo1 
            Bindings        =   "CadastroProdutos.frx":4EF1
            DataField       =   "nomegrupo"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   960
            TabIndex        =   20
            Top             =   615
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "Descricao"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dbcombo2 
            Bindings        =   "CadastroProdutos.frx":4F07
            DataField       =   "nomesub"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   960
            TabIndex        =   22
            Top             =   1200
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "Descricao"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dbcombo3 
            Bindings        =   "CadastroProdutos.frx":4F20
            DataField       =   "nomegrade"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   930
            TabIndex        =   26
            Top             =   2385
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "Descricao"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo DataCombo1 
            Bindings        =   "CadastroProdutos.frx":4F36
            CausesValidation=   0   'False
            Height          =   315
            Left            =   945
            TabIndex        =   24
            Top             =   1800
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "nome"
            BoundColumn     =   ""
            Text            =   ""
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Grupo:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   4
            Left            =   240
            TabIndex        =   131
            Top             =   360
            Width           =   1470
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Sub Grupo:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   9
            Left            =   240
            TabIndex        =   130
            Top             =   945
            Width           =   1635
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Grade:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   10
            Left            =   240
            TabIndex        =   129
            Top             =   2145
            Width           =   1425
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Fabricante"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   30
            Left            =   240
            TabIndex        =   128
            Top             =   1545
            Width           =   1425
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Detalhes do Produto"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   33
            Left            =   45
            TabIndex        =   127
            Top             =   120
            Width           =   6280
         End
      End
      Begin VB.CommandButton Command16 
         Caption         =   "Remover Preço"
         Height          =   315
         Left            =   7335
         Style           =   1  'Graphical
         TabIndex        =   157
         Top             =   3240
         Visible         =   0   'False
         Width           =   1560
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Nome para Balanças"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -69240
         TabIndex        =   147
         Top             =   405
         Width           =   3000
      End
      Begin VB.Label Label15 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Código para Balanças"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   -66120
         TabIndex        =   144
         Top             =   405
         Width           =   2535
      End
      Begin VB.Label Label14 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   580
         Left            =   -74880
         TabIndex        =   142
         Top             =   4140
         Width           =   11350
      End
      Begin VB.Label lblLabels 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Foto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   36
         Left            =   -74880
         TabIndex        =   106
         Top             =   430
         Width           =   5545
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Fornecedores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   -72105
         TabIndex        =   105
         Top             =   690
         Width           =   5940
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Tabelas de Preços"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   1695
         TabIndex        =   103
         Top             =   660
         Width           =   8775
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome Impresso na Nota"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   28
         Left            =   -73800
         TabIndex        =   100
         Top             =   795
         Width           =   2265
      End
      Begin VB.Label Label11 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Tabela de Preço Padrão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   260
         Left            =   -74880
         TabIndex        =   97
         Top             =   400
         Width           =   2650
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "% de ICMS:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   20
         Left            =   -68040
         TabIndex        =   72
         Top             =   1560
         Width           =   1200
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Código da Aliquota:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   19
         Left            =   -68040
         TabIndex        =   71
         Top             =   1080
         Width           =   2070
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "% de IPI:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   18
         Left            =   -68040
         TabIndex        =   70
         Top             =   3000
         Width           =   930
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Codigo N.B.N.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   17
         Left            =   -68040
         TabIndex        =   69
         Top             =   2520
         Width           =   1545
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Origem do Produto:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   16
         Left            =   -68040
         TabIndex        =   68
         Top             =   3480
         Width           =   2025
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Classificação Fiscal:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   15
         Left            =   -68040
         TabIndex        =   67
         Top             =   2040
         Width           =   2175
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Natureza de Operação:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   11
         Left            =   -74760
         TabIndex        =   66
         Top             =   3480
         Width           =   2430
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Unidade"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   3
         Left            =   -65640
         TabIndex        =   63
         Top             =   480
         Width           =   795
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   2
         Left            =   -73800
         TabIndex        =   62
         Top             =   480
         Width           =   930
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dt.Cadastro"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   -65880
         TabIndex        =   61
         Top             =   795
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Codigo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   555
         Index           =   0
         Left            =   -74880
         TabIndex        =   60
         Top             =   440
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Height          =   510
      Left            =   120
      TabIndex        =   90
      Top             =   2565
      Width           =   9465
      Begin VB.Label Label9 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         DataField       =   "nome"
         DataSource      =   "dtprod1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1260
         TabIndex        =   92
         Top             =   120
         Width           =   8070
      End
      Begin VB.Label Label10 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Produto:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   350
         Left            =   60
         TabIndex        =   91
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.TextBox retorno 
      Height          =   285
      Left            =   1560
      TabIndex        =   95
      Text            =   "Text8"
      Top             =   5070
      Width           =   570
   End
   Begin VB.TextBox CHAVEUNICA 
      CausesValidation=   0   'False
      DataField       =   "chaveunica"
      DataSource      =   "dtprod1"
      Height          =   285
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   96
      Top             =   4710
      Width           =   1065
   End
   Begin MSAdodcLib.Adodc TABELAPRECO 
      Height          =   330
      Left            =   1200
      Top             =   5190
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
   Begin MSAdodcLib.Adodc tabelaativa 
      Height          =   390
      Left            =   585
      Top             =   1035
      Visible         =   0   'False
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   688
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
      RecordSource    =   "select * from tabeladepreco WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc teste 
      Height          =   390
      Left            =   1860
      Top             =   1575
      Visible         =   0   'False
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   688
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
   Begin MSAdodcLib.Adodc dtgrupo 
      Height          =   330
      Left            =   4965
      Top             =   1605
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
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
      RecordSource    =   "select * from grupo order by descricao"
      Caption         =   "dtgrupo"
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
   Begin MSAdodcLib.Adodc dtgrade 
      Height          =   330
      Left            =   4845
      Top             =   1650
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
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
      RecordSource    =   "select * from grade order by descricao"
      Caption         =   "dtgrupo"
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
   Begin MSAdodcLib.Adodc dtsubgrupo 
      Height          =   330
      Left            =   4725
      Top             =   1650
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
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
      RecordSource    =   "select * from subgrupo"
      Caption         =   "dtgrupo"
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
   Begin VB.TextBox idsub 
      CausesValidation=   0   'False
      DataField       =   "idsubgrupo"
      DataSource      =   "dtprod1"
      Height          =   315
      Left            =   5025
      TabIndex        =   101
      Top             =   1065
      Visible         =   0   'False
      Width           =   675
   End
   Begin MSAdodcLib.Adodc dtfabricante 
      Height          =   330
      Left            =   450
      Top             =   720
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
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
      RecordSource    =   "select * from fabricante order by nome"
      Caption         =   "dtgrupo"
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
   Begin VB.TextBox cadastrofeito 
      CausesValidation=   0   'False
      DataField       =   "feito"
      DataSource      =   "dtprod1"
      Height          =   285
      Left            =   360
      TabIndex        =   99
      Top             =   435
      Visible         =   0   'False
      Width           =   840
   End
   Begin VB.Label Label17 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "RESULTADO DA BUSCA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   165
      TabIndex        =   164
      Top             =   105
      Width           =   7665
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   810
      Left            =   6000
      Picture         =   "CadastroProdutos.frx":4F51
      Top             =   8115
      Width           =   3765
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   870
      Left            =   75
      TabIndex        =   108
      Top             =   8070
      Width           =   11715
   End
End
Attribute VB_Name = "CadastroProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bAnulaEventoFormActive As Boolean
Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyF2 Then
        cmdAdd_Click
       ' MsgBox "TESTe"
    ElseIf KeyCode = vbKeyF3 Then
        cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
        cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
        If SSTab1.Tab = 3 Then
            If retorno <> "nao" Then
                cmdClose_Click
            Else
               retorno = ""
            End If
        Else
            cmdClose_Click
        End If
    ElseIf KeyCode = vbKeyF5 And SSTab1.Tab = 3 Then
        Command13_Click
    ElseIf KeyCode = vbKeyF6 And SSTab1.Tab = 3 Then
        If Command12.Enabled = True Then
            Command12_Click
        End If
    ElseIf KeyCode = vbKeyF7 And SSTab1.Tab = 3 Then
        If Command6.Enabled = True Then
            Command6_Click
        End If
    ElseIf KeyCode = vbKeyF8 And SSTab1.Tab = 3 Then
        Command8_Click
    ElseIf KeyCode = vbKeyF9 And SSTab1.Tab = 3 Then
        Command9_Click
    ElseIf KeyCode = vbKeyF10 Then
        Command18_Click
    ElseIf KeyCode = vbKeyF11 Then
        Command7_Click
    ElseIf KeyCode = vbKeyF12 Then
        Text4.SelLength = Len(Text4.Text)
        Text4.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
 
Private Sub Botao_Click(Index As Integer)
Select Case Index
  Case 0
  With Data1.Recordset
    If .RecordCount = 0 Then
              nRegnovo = 1
              .AddNew
              !Codigo = nRegnovo
              !DATACAD = Date
              .Update
              .MoveLast
              MaskEdBox1.SetFocus
           Else
             .MoveLast
             nCodigo = !Codigo + 1
             .AddNew
             !Codigo = nCodigo
             !DATACAD = Date
             .Update
             .MoveLast
             MaskEdBox1.SetFocus
            End If
    End With
    Case 1
       With Data1.Recordset
         If .AbsolutePosition + 1 > 0 And .RecordCount > 0 Then
             Data1.UpdateRecord
             
         End If
       
        End With
    Case 2
        Unload Me
    Case 3
    nRet = MsgBox("Confirma a exclusão do produto?", vbYesNo, "Exclusão")
        If nRet = 6 Then
           With Data1.Recordset
                
                If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
                    .Delete
                    .MoveNext
                 Else
                   If .RecordCount = 0 Then
                       MsgBox "Não existem mais registro para exclusão", vbCritical, "Exclusão"
                   End If
                 End If
           End With
        End If
End Select
End Sub

Private Sub botao_KeyPress(Index As Integer, KeyAscii As Integer)
MsgBox KeyAscii
End Sub

Private Sub btLimpar_Click()
On Error GoTo Cancela_carga
    If Len(dtprod1.Recordset!foto) > 0 Then
        dtprod1.Recordset!foto = ""
        picimagem.Picture = LoadPicture("")
        cdlimagem.filename = ""
    End If
Exit Sub
Cancela_carga:
    MsgBox Err.Description, vbExclamation
    Exit Sub
End Sub

Private Sub btNavegacao_Click(Index As Integer)
If Index = 0 Or Index = 3 Then
   
   dtprod1.ConnectionString = dtgrupo.ConnectionString
   dtprod1.RecordSource = "select * from cadproduto where 1>2"
   dtprod1.Refresh
   
   Set dtprod1.Recordset = PosicionaNoRegistro(Index, dtprod1.Recordset, Form1.lojaAtual.Recordset!Codigo, , dtgrupo.ConnectionString)
Else
   If dtprod1.Recordset.AbsolutePosition > 0 Then
 
      Set dtprod1.Recordset = PosicionaNoRegistro(Index, dtprod1.Recordset, Form1.lojaAtual.Recordset!Codigo, dtprod1.Recordset!CHAVEUNICA, dtgrupo.ConnectionString)
      
   End If
End If
       
End Sub
Function PosicionaNoRegistro(nTipoDePosicionamento As Integer, rstRecordset As ADODB.Recordset, nLoja As Integer, Optional nPosicaoAtual As Long, Optional cStringConexao As String) As ADODB.Recordset
On Error GoTo dkjsjdsjk
Dim cCampoIDUnico  As String
Dim vQueryBasica  As Variant
Dim cQueryBasica  As String
Dim cNomeTabela As String
vQueryBasica = Split(rstRecordset.Source, "where")
 
If UBound(vQueryBasica) > 0 Then
    For i = 0 To rstRecordset.Fields.Count - 1
        For j = 0 To rstRecordset.Fields(i).Properties.Count - 1
            If rstRecordset.Fields(i).Properties(j).Value = True And rstRecordset.Fields(i).Properties(j).Name = "ISAUTOINCREMENT" Then
               cCampoIDUnico = rstRecordset.Fields(i).Name
               cNomeTabela = rstRecordset.Fields(i).Properties(1).Value
               Exit For
            End If
        Next
    Next
     
    If nTipoDePosicionamento = 0 Or nTipoDePosicionamento = 3 Then
        Set rstRecordset = PrimeiroOuUltimoRegistro(cNomeTabela, cCampoIDUnico, nLoja, cStringConexao, nTipoDePosicionamento)
    ElseIf nTipoDePosicionamento = 1 Or nTipoDePosicionamento = 2 Then
           Set rstRecordset = AnteriorOuSeguinteRegistro(cNomeTabela, cCampoIDUnico, nLoja, cStringConexao, nTipoDePosicionamento, nPosicaoAtual)
    End If
    Set PosicionaNoRegistro = rstRecordset
End If
Exit Function
dkjsjdsjk:
MsgBox Err.Description
Resume Next
End Function
Function PrimeiroOuUltimoRegistro(cNomeTabela As String, cCampoID As String, nLojaAtual As Integer, cStringConexao As String, nTipoPosicionamento As Integer) As ADODB.Recordset
On Error GoTo sdsdskj
        Dim cStringSQL As String
        cStringSQL = "select * from " & cNomeTabela & " where " & cCampoID & " IN (select " & IIf(nTipoPosicionamento = 0, "min", "max") & "(" & cCampoID & ") from " & cNomeTabela & " where loja=" & nLojaAtual & ")"
        
        Dim tmpConexao As New ADODB.Connection
        Dim tmpRecordset As New ADODB.Recordset
        tmpConexao.CursorLocation = adUseClient
         
        tmpConexao.Open cStringConexao
        
        tmpRecordset.Open cStringSQL, tmpConexao, adOpenStatic, adLockOptimistic
                  
        
        
        Set PrimeiroOuUltimoRegistro = tmpRecordset
Exit Function
sdsdskj:
MsgBox Err.Description
Resume Next
End Function

Function AnteriorOuSeguinteRegistro(cNomeTabela As String, cCampoID As String, nLojaAtual As Integer, cStringConexao As String, nTipoPosicionamento As Integer, nPosicaoAtual As Long) As ADODB.Recordset
On Error GoTo sdsdskj
        Dim cStringSQL As String
        cStringSQL = "select * from " & cNomeTabela & " where " & cCampoID & " IN (select " & IIf(nTipoPosicionamento = 1, "max", "min") & "(" & cCampoID & ") from " & cNomeTabela & " where loja=" & nLojaAtual & " and " & cCampoID & IIf(nTipoPosicionamento = 1, "<", ">") & nPosicaoAtual & " )"
        
        Dim tmpConexao As New ADODB.Connection
        Dim tmpRecordset As New ADODB.Recordset
        tmpConexao.CursorLocation = adUseClient
         
        tmpConexao.Open cStringConexao
        
        tmpRecordset.Open cStringSQL, tmpConexao, adOpenStatic, adLockOptimistic
                  
        Set AnteriorOuSeguinteRegistro = tmpRecordset
Exit Function
sdsdskj:
MsgBox Err.Description
Resume Next
End Function

Function VerificaSeProdutoPodeSerExcluido(nCodigoProduto As Integer, nLojaAtual As Integer, cStringConexao As String) As Boolean

On Error GoTo dfdfdjkjk

Dim tmp_conn As New ADODB.Connection
Dim cStringSQL As String

tmp_conn.Open cStringConexao

cStringSQL = " SELECT count(*) total_registros FROM   DadosMoviEstoque INNER JOIN " & _
            " ItensMovEstoque ON DadosMoviEstoque.codigo = ItensMovEstoque.codigo " & _
            " WHERE  (ItensMovEstoque.codprod IN (SELECT  chaveunica " & _
            " From ItensgradeProduto WHERE  (codigo IN (SELECT     chaveunica " & _
            " From CADPRODUTO WHERE  codigo = " & nCodigoProduto & " AND loja = " & nLojaAtual & ")))) AND (DadosMoviEstoque.feito = 'S') AND ItensMovEstoque.NOMEMOV<>'ENTRADA DO SALDO INICIAL'"


If tmp_conn.Execute(cStringSQL)!total_registros = 0 Then
   VerificaSeProdutoPodeSerExcluido = True
End If

Exit Function
dfdfdjkjk:
MsgBox Err.Description
Resume Next
End Function



Private Sub btNavegacao_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
 Atalhos KeyCode, Shift
End Sub

Private Sub cbEscolherFoto_Click()
    On Error GoTo Cancela_carga
    
    If Len(dtprod1.Recordset!foto) > 0 Then
        btLimpar_Click
    End If
        cdlimagem.ShowOpen
        
        On Error GoTo erro_na_carga
            picimagem = LoadPicture(cdlimagem.filename)
        On Error GoTo 0
        On Error GoTo 0
        Exit Sub

Cancela_carga:
    If Err.Number <> cdlCancel Then
        MsgBox Err.Description, vbExclamation
    Else
        Exit Sub
    End If

erro_na_carga:
    MsgBox Err.Description, vbExclamation
    Exit Sub
End Sub

Private Sub chaveunica_Change()
On Error GoTo errotetste
            If Index = 0 Then
                Dim vChaveItensGrade As Currency
                
                tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & " order by cor,tamanho"
                tabeladegrades.Refresh

                If Val(cadastrofeito) = 1 Then
                   Check1.Enabled = False
                   Check2.Enabled = False
                   If Check1.Value = 1 And Len(Trim(TXTFIELDS(12))) = 0 Then
                      TXTFIELDS(12).Locked = False
                      dbcombo3.Locked = False
                   Else
                      TXTFIELDS(12).Locked = True
                      dbcombo3.Locked = True
                   End If
                   If Check1.Value = 1 And tabeladegrades.Recordset.RecordCount > 0 Then
                       Command12.Enabled = False
                   End If
                   If Check2.Value = 0 Then
                      Command6.Enabled = False
                   Else
                      Command6.Enabled = True
                   End If
                End If
                data2.RecordSource = "select  FORNECEPRODUTO.codigo,FORNECEDORES.NOME fornecedor,FORNECEPRODUTO.PRECOCOMPRA ,FORNECEPRODUTO.codigoforn from FORNECEDORES INNER JOIN FORNECEPRODUTO ON FORNECEDORES.IDUNICO = FORNECEPRODUTO.CODIGOFORN where FORNECEPRODUTO.codigo=" & Val(CHAVEUNICA)
                data2.Refresh
                
                If Not dtprod1.Recordset.EOF And dtprod1.Recordset.AbsolutePosition > 0 Then
                    If Len(dtprod1.Recordset!foto) = 0 Then
                        cdlimagem.filename = ""
                        Me.picimagem.Picture = LoadPicture("")
                    End If
                End If
                
                If Len(TXTFIELDS(8).Text) > 0 Then
                   dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE  codigo=" & Val(TXTFIELDS(8)) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
                   dtgrupo.Refresh
                   With dtgrupo.Recordset
                        If .RecordCount > 0 Then
                           dbcombo1 = !descricao
                        End If
                   End With
                   dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY DESCRICAO"
                   dtgrupo.Refresh
                End If
                
                If Len(Trim(TXTFIELDS(10))) > 0 Then
                    If Not IsNull(dtprod1.Recordset!idsubgrupo) Then
                       If Len(Trim(dtprod1.Recordset!idsubgrupo)) > 0 Then
                          dtsubgrupo.RecordSource = "SELECT * FROM SUBGRUPO WHERE CHAVEUNICA=" & dtprod1.Recordset!idsubgrupo
                          dtsubgrupo.Refresh
                          With dtsubgrupo.Recordset
                               If .RecordCount > 0 Then
                                  dbcombo2 = !descricao
                               End If
                          End With
                       End If
                   End If
                End If
                If Len(Trim(TXTFIELDS(6))) > 0 Then
                    If Not IsNull(dtprod1.Recordset!fabricante) Then
                       If Len(Trim(dtprod1.Recordset!fabricante)) > 0 Then
                          dtfabricante.RecordSource = "SELECT * FROM fabricante WHERE codigo=" & dtprod1.Recordset!fabricante & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                          dtfabricante.Refresh
                          With dtfabricante.Recordset
                               If .RecordCount > 0 Then
                                  DataCombo1 = !Nome
                               End If
                          End With
                       End If
                   End If
                Else
                   DataCombo1 = ""
                End If
                If Len(TXTFIELDS(12)) > 0 Then
                   With dtgrade.Recordset
                        If .RecordCount > 0 Then
                           .MoveFirst
                           .Find ("codigo='" & TXTFIELDS(12) & "'")
                           If Not .EOF Then
                               dbcombo3 = !descricao
                            End If
                        End If
                   End With
                End If
                
                tabelaativa.RecordSource = "select * from tabeladepreco WHERE Loja=" & Form1.lojaAtual.Recordset!Codigo
                tabelaativa.Refresh
                
                'If tabeladegrades.Recordset.RecordCount > 0 Then
                '    Dim vCodProduto, vChaveProduto As Double
                '    tabeladegrades.Recordset.MoveFirst
                '    While Not tabeladegrades.Recordset.EOF
                '        vChaveItensGrade = tabeladegrades.Recordset!CHAVEUNICA
                '        TABELAPRECO.RecordSource = "select * from  Itenstabelapreco where codigoproduto=" & Val(vChaveItensGrade)
                '        TABELAPRECO.Refresh
                '        If TABELAATIVA.Recordset.RecordCount > 0 Then
                '            TABELAATIVA.Recordset.MoveFirst
                '            If TABELAPRECO.Recordset.RecordCount > 0 Then
                '                TABELAPRECO.Recordset.MoveFirst
                '                With TABELAPRECO.Recordset
                '                    While Not TABELAATIVA.Recordset.EOF
                '                        .Find ("codigo=" & TABELAATIVA.Recordset!CHAVEUNICA)
                '                        If .EOF Then
                '                            .MoveFirst
                '                            vCodProduto = !CodigoProduto
                '                            vChaveProduto = IIf(IsNull(!codigoitem) = True, 0, !codigoitem)
                '                            .AddNew
                '                            !codigo = TABELAATIVA.Recordset!CHAVEUNICA
                '                            !CodigoProduto = vCodProduto
                '                            !codigoitem = vChaveProduto
                '                            !precovenda = 0
                '                            .Update
                '                        End If
                '                        TABELAATIVA.Recordset.MoveNext
                '                    Wend
                '                End With
                '            End If
                '        End If
                '        tabeladegrades.Recordset.MoveNext
                '    Wend
                'End If
                
                TABELAPRECO.RecordSource = "select itenstabelapreco.chaveunica,Tabeladepreco.chaveunica CodigoTabela,itensgradeproduto.cor, itensgradeproduto.codbarraint , Tabeladepreco.descricao Tabela , itenstabelapreco.precovenda  preco from tabeladepreco inner join itenstabelapreco on itenstabelapreco.codigo=tabeladepreco.chaveunica inner join itensgradeproduto on  itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto   where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & ")"
                TABELAPRECO.Refresh
                DataGrid3.Refresh
            
            End If
           
            
Exit Sub
errotetste:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Check1_Click()
If Check1.Enabled = True Then
   If Check1.Value = 0 Then
       Command12.Enabled = False
   Else
      Command12.Enabled = True
   End If
End If
End Sub

Private Sub Check1_GotFocus()
   Check1.BackColor = &HC0FFFF
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
If Check1.Enabled = True Then
   If Check1.Value = 0 Then
       Command12.Enabled = False
   Else
      Command12.Enabled = True
   End If
End If
If KeyAscii = 13 Then
    Check2.SetFocus
   
End If

End Sub

Private Sub Check1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Check1_LostFocus()
  Check1.BackColor = &H8000000A
End Sub

Private Sub Check2_Click()
If Check2.Enabled = True Then
   If Check2.Value = 0 Then
      Command6.Enabled = False
   Else
      Command6.Enabled = True
   End If
End If
End Sub

Private Sub Check2_GotFocus()
    Check2.BackColor = &HC0FFFF
End Sub

Private Sub Check2_KeyPress(KeyAscii As Integer)
If Check2.Enabled = True Then
   If Check2.Value = 0 Then
      Command6.Enabled = False
   Else
      Command6.Enabled = True
   End If
End If
If KeyAscii = 13 Then
   Check3.SetFocus
End If
End Sub

Private Sub Check2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Check2_LostFocus()
  Check2.BackColor = &H8000000F
End Sub

Private Sub Check3_GotFocus()
    Check3.BackColor = &HC0FFFF
End Sub

Private Sub Check3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub Check3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Check3_LostFocus()
Check3.BackColor = &H8000000F
End Sub

Private Sub Check4_GotFocus()
 Check4.BackColor = &HC0FFFF
End Sub

Private Sub Check4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       SendKeys "{TAB}"
    End If
End Sub

Private Sub Check4_LostFocus()
    Check4.BackColor = &H8000000F
End Sub

Private Sub ckRepetir_Click()

End Sub

Private Sub cmdAdd_Click()
 On Error GoTo AddErr
  'If Index = 0 Then
    dtprod1.RecordSource = "select max(codigo) as expr1 from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo
    dtprod1.Refresh
    dtprod1.Recordset.MoveLast
    If IsNull(dtprod1.Recordset!EXPR1 + 1) Then
       nCodProdXX = 1
    Else
       nCodProdXX = dtprod1.Recordset!EXPR1 + 1
    End If
    dtprod1.RecordSource = "select * from cadproduto where codigo=" & nCodProdXX & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
    dtprod1.Refresh
  
 'End If
  
  With dtprod1.Recordset
  
                 .AddNew
                 !Codigo = nCodProdXX
                 !Loja = Form1.lojaAtual.Recordset!Codigo
                 !DATACAD = Date
                 !margemdelucro = 0
                 !minimo = 0
                 !MAXIMO = 0
                 !bloqueado = 0
                 !francionado = 0
                 !comissaoadicional = 0
                 !ultimopreco = 0
                 !grade = 0
                 !feito = 0
                 !COR = 0
                 .Update
                 nCodigoChaveUnica = dtprod1.Recordset!CHAVEUNICA
                 dtprod1.Refresh
                 Check1.Enabled = True
                 Check2.Enabled = True
                 TXTFIELDS(12).Locked = False
                 dbcombo3.Locked = False
                 SSTab1.Tab = 0
                 TXTFIELDS(1).SetFocus
                 
                 
            End With
            With data2.Recordset
                 .AddNew
                 !Codigo = nCodigoChaveUnica
                 .Update
            End With
            
  Exit Sub
AddErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cmdClose_Click()
If MsgBox("Você deseja sair da tela de Cadastro de Produtos?", vbInformation + vbYesNo, "Automação - DinnamuS") = vbYes Then
    Unload Me
End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cmdDelete_Click()
 On Error GoTo DeleteErr
 If dtprod1.Recordset.RecordCount > 0 Then
    nCodigoAtual = dtprod1.Recordset!CHAVEUNICA
    dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigoAtual
 End If
 dtprod1.Refresh
 
With dtprod1.Recordset
       
        nRet = MsgBox("Confirma exclusão do produto ?", vbYesNo, "Cadastro de produtos")
        If nRet = 6 Then
           If .RecordCount > 0 Then
               With tabeladegrades.Recordset
                    If .RecordCount > 0 Then
                        .MoveFirst
                        .Find ("jafeito='S'")
                        If Not .EOF Then
                            If Not VerificaSeProdutoPodeSerExcluido(dtprod1.Recordset!Codigo, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) Then
                               MsgBox "Não pode apagar produto ja INICIADO"
                               Exit Sub
                            End If
                        End If
                    End If
               End With
               
              .Delete
              
              If .RecordCount > 0 Then
                 .MoveLast
              End If
           End If
        End If
 
 End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
    With tabeladegrades.Recordset
          If .RecordCount > 0 Then
             .MoveFirst
             .Update
          End If
    End With
    
    If dtprod1.Recordset.AbsolutePosition > 0 Then
        If IsNull(dtprod1.Recordset!foto) Or Len(dtprod1.Recordset!foto) = 0 Then
            If Len(cdlimagem.filename) > 0 And Me.picimagem.Picture <> 0 Then
                Call SalvaImagensGrandes(dtprod1.Recordset.Fields("Foto"), cdlimagem.filename)
            Else
                dtprod1.Recordset!foto = ""
            End If
        End If
        With dtprod1.Recordset
              !feito = 1
              .Update
              .MoveLast
        End With
    End If
    cdlimagem.filename = ""
    Me.picimagem.Picture = LoadPicture("")
    
    dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE CODIGO=NULL"
    dtprod1.Refresh
     
    SSTab1.Tab = 0
    Text4.SetFocus

Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Combo1_GotFocus()
Combo1.BackColor = &HC0FFFF
 
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           SSTab1.Tab = 3
           gradedeprodutos.SetFocus
           gradedeprodutos.Col = 0
        End If
End Sub

Private Sub Combo1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Combo1_LostFocus()
    Combo1.BackColor = &H80000005
End Sub

Private Sub Command1_Click()
On Error GoTo eroror
            
    cadgrupos.Show 1
    
Exit Sub
eroror:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command10_Click()
            ConsultaFornece.Show 1
            data2.RecordSource = "select  FORNECEPRODUTO.codigo,FORNECEDORES.NOME fornecedor,FORNECEPRODUTO.PRECOCOMPRA ,FORNECEPRODUTO.codigoforn from FORNECEDORES INNER JOIN FORNECEPRODUTO ON FORNECEDORES.IDUNICO = FORNECEPRODUTO.CODIGOFORN where FORNECEPRODUTO.codigo=" & Val(CHAVEUNICA)
            data2.Refresh
            DataGrid2.SetFocus
End Sub

Private Sub Command10_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command11_Click()
            fornecedores.Show 1
End Sub

Private Sub Command11_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command12_Click()
On Error GoTo eroroskdj

 With CadastroProdutos
        If dtprod1.Recordset.AbsolutePosition <= 0 Then
           Exit Sub
        End If
        If Check1.Value <> 1 Then
           Exit Sub
        End If
        If Len(.TXTFIELDS(12)) > 0 Then
           dtgrade.RecordSource = "SELECT * FROM GRADE WHERE CODIGO=" & Val(.TXTFIELDS(12)) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           dtgrade.Refresh
           nChaveUNGrade = dtgrade.Recordset!CHAVEUNICA
           ITENSGRADES.RecordSource = "SELECT * FROM ITENSTABGRADE where CODIGO=" & nChaveUNGrade
         
           ITENSGRADES.Refresh
           
           
           If ITENSGRADES.Recordset.RecordCount > 0 Then
              ITENSGRADES.Recordset.MoveFirst
           Else
               MsgBox "Produto sem grade"
           End If
            
        nCodSequencia = 1
        With tabeladegrades.Recordset
              If .RecordCount >= 0 And .RecordCount = 1 Then
                  .MoveFirst
                  
                  If IsNull(!precovenda) And IsNull(!COR) And IsNull(!tamanho) Then
                     .Delete
                  End If
                  
              End If
              
        End With
        While Not ITENSGRADES.Recordset.EOF
              .tabeladegrades.Recordset.AddNew
             
              .tabeladegrades.Recordset!Codigo = dtprod1.Recordset!CHAVEUNICA
             
              .tabeladegrades.Recordset!tamanho = ITENSGRADES.Recordset!tamanho
              
              .tabeladegrades.Recordset!precocompra = dtprod1.Recordset!ultimopreco
              .tabeladegrades.Recordset!estoqueinicial = 0
              .tabeladegrades.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
              
              .tabeladegrades.Recordset!precovenda = 0
              
              .tabeladegrades.Recordset.Update
              cCodbarraint = "789" & Repli("0", 9 - Len(Trim(.tabeladegrades.Recordset!CHAVEUNICA))) & Trim(Str(.tabeladegrades.Recordset!CHAVEUNICA))
              cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
              .tabeladegrades.Recordset!codbarraint = cCodbarraint
             .tabeladegrades.Recordset.Update
              
              
              ITENSGRADES.Recordset.MoveNext
              nCodSequencia = nCodSequencia + 1
        Wend
        Else
              nCodSequencia = 1
              .tabeladegrades.Recordset.AddNew
              .tabeladegrades.Recordset!Codigo = dtprod1.Recordset!CHAVEUNICA
              .tabeladegrades.Recordset.Update
              
              cCodbarraint = "789" & Repli("0", 9 - Len(Trim(.tabeladegrades.Recordset!CHAVEUNICA))) & Trim(Str(.tabeladegrades.Recordset!CHAVEUNICA))
              cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
              
              .tabeladegrades.Recordset!codbarraint = cCodbarraint
              
              
        End If
        .tabeladegrades.Refresh
        gradedeprodutos.SetFocus
         
        Exit Sub
eroroskdj:
        MsgBox Err.Description
        
   Resume Next
   End With
End Sub

Private Sub Command13_Click()
On Error GoTo eroror
            With tabeladegrades.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                    If .RecordCount > 0 Then
                         dadosmovest.Refresh
                         'Gerando Movimentção
                         With dadosmovest.Recordset
                                     
                                    .AddNew
                                    !codmov = "1"
                                    !nomemov = "ENTRADA DO SALDO INICIAL"
                                    !tipomov = "E"
                                    !Data = Date
                                    !feito = "S"
                                    
                                    .Update
                                    
                                    '.Requery
                         End With
                         itensmovest.Refresh
                         .MoveFirst
                         cSalvaCriterio = TABELAPRECO.RecordSource
                         TABELAPRECO.RecordSource = "SELECT * FROM ITENSTABELAPRECO WHERE CODIGO=NULL"
                         TABELAPRECO.Refresh
                         
                         While Not .EOF
                                    'Gerando Saldo Inicial
                                    If IsNull(tabeladegrades.Recordset!jafeito) Then
                                       With itensmovest.Recordset
                                            .AddNew
                                             
                                            !Codigo = dadosmovest.Recordset!Codigo
                                            !codprod = tabeladegrades.Recordset!CHAVEUNICA
                                            !descricao = dtprod1.Recordset!Nome
                                            !codmov = "1"
                                            !nomemov = "ENTRADA DO SALDO INICIAL"
                                            !tipomov = "E"
                                            !Data = Date
                                            !quantidade = tabeladegrades.Recordset!estoqueinicial
                                            !Preco = tabeladegrades.Recordset!precocompra
                                            !Total = tabeladegrades.Recordset!precocompra * tabeladegrades.Recordset!estoqueinicial
                                            !ref = tabeladegrades.Recordset!Referencia
                                            !codcor = tabeladegrades.Recordset!codicorprod
                                            !codtam = tabeladegrades.Recordset!tamanho
                                            !Loja = Form1.lojaAtual.Recordset!Codigo
                                            
                                            .Update
                                       End With
                                       With tabelaativa.Recordset
                                            .MoveFirst
                                            While Not .EOF
                                                       With TABELAPRECO.Recordset
                                                            .AddNew
                                                            !Codigo = tabelaativa.Recordset!CHAVEUNICA
                                                            !CodigoProduto = tabeladegrades.Recordset!CHAVEUNICA
                                                            !precovenda = tabeladegrades.Recordset!precovenda
                                                            .Update
                                                        End With
                                                       .MoveNext
                                             Wend
                                       End With
                                    End If
                                   !jafeito = "S"
                                   .Update
                                   .MoveNext
                         Wend
                         'TABELAPRECO.RecordSource = "select itenstabelapreco.chaveunica,itensgradeproduto.codbarraint , Tabeladepreco.descricao Tabela , itenstabelapreco.precovenda preco from tabeladepreco inner join itenstabelapreco on itenstabelapreco.codigo=tabeladepreco.chaveunica inner join itensgradeproduto on  itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto   where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & ")"
                         TABELAPRECO.RecordSource = "select itenstabelapreco.chaveunica,itensgradeproduto.cor ,itensgradeproduto.codbarraint , Tabeladepreco.chaveunica CodigoTabela ,Tabeladepreco.descricao Tabela , itenstabelapreco.precovenda preco from tabeladepreco inner join itenstabelapreco on itenstabelapreco.codigo=tabeladepreco.chaveunica inner join itensgradeproduto on  itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto   where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & ")"
                         TABELAPRECO.Refresh
                      End If
                      .MoveFirst
                    End If
            End With
Exit Sub
eroror:
MsgBox Err.Description
Resume Next
End Sub

 
Private Sub Command14_Click()
On Error Resume Next

If tabeladegrades.Recordset.AbsolutePosition > 0 Then
   bAnulaEventoFormActive = True
   RefAdicionais.cRefAdicional = ""
    
   RefAdicionais.lblNome = TXTFIELDS(1)
   RefAdicionais.nIdGrade = tabeladegrades.Recordset!CHAVEUNICA
   RefAdicionais.Show 1
End If

End Sub

Private Sub Command15_Click()
On Error GoTo errere
          If data2.Recordset.RecordCount > 0 Then
            nCodigoForn = data2.Recordset!codigoforn
            cSaldaCriterio = data2.RecordSource
            data2.RecordSource = "select  * from FORNECEPRODUTO where codigo=" & Val(CHAVEUNICA) & " and codigoforn=" & nCodigoForn
            data2.Refresh
            With data2.Recordset
                 If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    .Delete
                    .MoveNext
                 End If
            End With
            data2.RecordSource = cSaldaCriterio
            data2.Refresh
           End If
Exit Sub
errere:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command15_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command16_Click()
On Error GoTo errere
            With data2.Recordset
                 If .RecordCount > 0 Then
                    .Update
                 End If
            End With
Exit Sub
errere:
MsgBox Err.Description
End Sub

Private Sub Command16_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command17_Click()
On Error GoTo errere
    
    fabricantes.Show 1

Exit Sub
errere:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command18_Click()
    RelPosEst.TIPO = "POSESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command2_Click()
            cadgrades.Show 1
End Sub

Private Sub Command3_Click()
            Aliquotas.Show 1
            SSTab1.Tab = 2
            dbcombo7.SetFocus
End Sub

Private Sub Command4_Click()
            ClassificacaoFiscal.Show 1
End Sub

Private Sub Command5_Click()
            NaturezaOperacaoes.Show 1
End Sub

Private Sub Command6_Click()
         If dtprod1.Recordset.AbsolutePosition <= 0 Then
            Exit Sub
         End If
        ConsultaCores.Show 1
        retorno = "nao"
        'tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & " order by cor,tamanho"
        'tabeladegrades.Refresh
         
        End Sub

Private Sub Command7_Click()
    RelPosEst.TIPO = "MOVIESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command8_Click()
On Error GoTo errroisas
  If dtprod1.Recordset.AbsolutePosition <= 0 Then
     Exit Sub
  End If
  nRet = MsgBox("Confirma a Exclusão do item selecionado na GRADE ?", vbYesNo, "Cadastro de Produtos")
            If nRet = 6 Then
            With tabeladegrades.Recordset
                 If .AbsolutePosition > 0 And .RecordCount > 0 Then
                     If IsNull(!jafeito) Then
                        .Delete
                        .MoveNext
                     Else
                         MsgBox "Voce não pode apaga produto ja INICIADO"
                    End If
                 End If
            End With
            End If
'gradedeprodutos.SetFocus
Exit Sub
errroisas:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command9_Click()
On Error GoTo errorsas
  If dtprod1.Recordset.AbsolutePosition <= 0 Then
     Exit Sub
  End If

            nRet = MsgBox("Confirma a Exclusão de TODA A GRADE ?", vbYesNo, "Cadastro de Produtos")
            If nRet = 6 Then
            With tabeladegrades.Recordset
                 If .AbsolutePosition + 1 > 0 And .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                        
                       If IsNull(!jafeito) Then
                           .Delete
                       End If
                      .MoveNext
                       
                 Wend
                 tabeladegrades.Refresh
                 
                 'gradedeprodutos.SetFocus
                 End If
            End With
            End If
            Exit Sub
            
errorsas:
            MsgBox Err.Description
            Resume Next
            
End Sub

 
Private Sub DataCombo2_GotFocus()
            dtsubgrupo.RecordSource = "select * from subgrupo where codgrupo='" & TXTFIELDS(8) & "' order by descricao"
            dtsubgrupo.Refresh
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo asdkaskdj

                dtfabricante.RecordSource = "SELECT * FROM fabricante WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                dtfabricante.Refresh
Exit Sub
asdkaskdj:
MsgBox Err.Description
Resume Next
 
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo errodtsubgrupi
    With dtfabricante.Recordset
    If Len(Trim(DataCombo1)) > 0 Then
           If .RecordCount > 0 Then
           .MoveFirst
           .Find ("nome='" & DataCombo1 & "'")
           If .EOF Then
              MsgBox "Não achou o fabricante"
              DataCombo1 = ""
              TXTFIELDS(6) = ""
              DataCombo1.SetFocus
           Else
              TXTFIELDS(6) = !Codigo
           End If
           Else
                DataCombo1 = ""
                 TXTFIELDS(6) = ""
           End If
    Else
         DataCombo1 = ""
         TXTFIELDS(6) = ""
    End If
    
   End With
     
 dbcombo2.BackColor = &H80000005
   Exit Sub
errodtsubgrupi:
   MsgBox Err.Description
   Resume Next
        
        
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo DKJFDKJFK
    If KeyAscii = 13 Then
        dtprod1.RecordSource = "select * from cadproduto where codigo=" & dtprod1.Recordset!Codigo & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
        dtprod1.Refresh
        chaveunica_Change
    
    End If
Exit Sub
DKJFDKJFK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF12 Then
           Text4.SetFocus
End If
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And DataGrid2.Col = 1 Then
    SendKeys "{down}" + "{left}"
End If
End Sub

Private Sub datPrimaryRs_Reposition()
            datPrimaryrs.Caption = "Registro " & datPrimaryrs.Recordset.AbsolutePosition + 1
            tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & TXTFIELDS(0) & "'"
            tabeladegrades.Refresh
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataGrid3_KeyPress(KeyAscii As Integer)
On Error GoTo DKJFDKJFK
If KeyAscii = 13 Then
   Dim nTipoMudanca As Integer, nRet As String, nPosOriginal As Integer
   Dim cPrecoAtual As String

   cPrecoAtual = DataGrid3.Columns(3).Text
   nRet = InputBox("Informe o novo Preço", "Mundança de Preço", cPrecoAtual)
   nPosOriginal = TABELAPRECO.Recordset.AbsolutePosition
   If Len(Trim(nRet)) > 0 And IsNumeric(nRet) Then
      
     nretMudanca = MudarPrecoProduto(CCur(nRet), TABELAPRECO.Recordset!CHAVEUNICA, TABELAPRECO.Recordset!codigotabela, IIf(ckRepetir.Value = 1, True, False), IIf(ckTabelaDependentes.Value = 1, True, False))
     
     For i = 1 To nPosOriginal
        SendKeys "{down}"
      Next
   End If
   
End If
Exit Sub
DKJFDKJFK:
MsgBox Err.Description
Resume Next
End Sub

Function MudarPrecoProduto(nPreco As Currency, nChaveProduto As Long, nCodigoTabela As Integer, bTipoMudanca As Boolean, bTabelasDependentes As Boolean)
On Error GoTo kdjfdkjfk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection
Dim lstPrecos As New ADODB.Recordset
Dim lstPrecosDependentes  As ADODB.Recordset
Dim nPrecoDependentes As Currency
Dim nNovoPreco As Currency
Dim nIdTabela As Integer
 
cnConexao.CursorLocation = adUseClient
cnConexao.Open Form1.lojaAtual.ConnectionString
cnConexao.IsolationLevel = adXactReadUncommitted
 

cnConexao.BeginTrans

If bTipoMudanca Then
   cStringSQL = "select itenstabelapreco.codigoproduto,itenstabelapreco.chaveunica,tabeladepreco.codigo codigotabela,tabeladepreco.margemdeLucro from itenstabelapreco inner join tabeladepreco on tabeladepreco.chaveunica=itenstabelapreco.codigo  WHERE CODIGOPRODUTO IN (SELECT CHAVEUNICA FROM ITENSGRADEPRODUTO WHERE CODIGO=" & CHAVEUNICA & ") AND itenstabelapreco.codigo=" & nCodigoTabela
Else
   cStringSQL = "select itenstabelapreco.codigoproduto, itenstabelapreco.chaveunica,tabeladepreco.codigo codigotabela,tabeladepreco.margemdeLucro from itenstabelapreco inner join tabeladepreco on tabeladepreco.chaveunica=itenstabelapreco.codigo  WHERE itenstabelapreco.chaveunica =" & nChaveProduto
End If

Set lstPrecos = cnConexao.Execute(cStringSQL)

With lstPrecos
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              
              cnConexao.Execute "update ItensTabelaPreco set precovenda=" & Replace(CStr(nPreco), ",", ".") & " where chaveunica=" & !CHAVEUNICA
              
              
              If bTabelasDependentes Then
                 cStringSQL = "select itenstabelapreco.chaveunica ,itenstabelapreco.precovenda,tabeladepreco.margemdelucro,tabeladepreco.tabelabase from itenstabelapreco inner join tabeladepreco on itenstabelapreco.codigo=tabeladepreco.chaveunica where itenstabelapreco.codigoproduto=" & !CodigoProduto & " and tabeladepreco.tabelabase=" & !codigotabela
                 
                 Set lstPrecosDependentes = cnConexao.Execute(cStringSQL)
                 
                 With lstPrecosDependentes
                       If .RecordCount > 0 Then
                          .MoveFirst
                          While Not .EOF
                                    If IsNumeric(!margemdelucro) Then
                                          
                                         nPrecoDependentes = Round(nPreco * (Abs(!margemdelucro) / 100), 2)
                                         If !margemdelucro > 0 Then
                                             nNovoPreco = nPreco + nPrecoDependentes
                                         Else
                                             nNovoPreco = nPreco - nPrecoDependentes
                                         End If
                                         cnConexao.Execute "update ItensTabelaPreco set precovenda=" & Replace(CStr(nNovoPreco), ",", ".") & " where chaveunica=" & !CHAVEUNICA
                                    End If
                                    .MoveNext
                          Wend
                       End If
                 End With
                 cnConexao.Execute cStringSQL
              End If
              
              
              
              
              .MoveNext
            
        Wend
     End If

End With
If cnConexao.Errors.Count = 0 Then
   cnConexao.CommitTrans
    
Else
   cnConexao.RollbackTrans
End If

cnConexao.Close
Set cnConexao = Nothing

TABELAPRECO.Refresh
Exit Function
kdjfdkjfk:
MsgBox Err.Description
Resume Next
End Function


Private Sub DataGrid3_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub dbcombo1_GotFocus()
dtgrupo.Refresh
 dbcombo1.BackColor = &HC0FFFF
  
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    
   DBCombo1_LostFocus
End If
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo errouxaas
        If dtgrupo.Recordset.RecordCount > 0 Then
            If Len(Trim(dbcombo1)) > 0 Then
            dtgrupo.Recordset.MoveFirst
            dtgrupo.Recordset.Find ("DESCRICAO='" & dbcombo1 & "'")
            If dtgrupo.Recordset.EOF Then
               MsgBox "Nao existe o grupo"
               TXTFIELDS(8) = ""
               dbcombo1 = ""
            Else
               TXTFIELDS(8) = dtgrupo.Recordset!Codigo
               TXTFIELDS(10).SetFocus
            End If
            Else
                 TXTFIELDS(10).SetFocus
                 TXTFIELDS(8) = ""
               dbcombo1 = ""
            End If
        
        End If
         
dbcombo1.BackColor = &H80000005
Exit Sub
errouxaas:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo2_GotFocus()
         On Error GoTo KDJKSD
         If Len(Trim(TXTFIELDS(8))) > 0 Then
        dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE CODIGO=" & TXTFIELDS(8) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
        dtgrupo.Refresh
        If Not dtgrupo.Recordset.EOF Then
           dtsubgrupo.RecordSource = "select * from subgrupo where CODGRUPO=" & dtgrupo.Recordset!CHAVEUNICA & " order by descricao"
           dtsubgrupo.Refresh
        End If
        dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
        dtgrupo.Refresh
        dbcombo2.BackColor = &HC0FFFF
  
        End If
        Exit Sub
KDJKSD:
        MsgBox Err.Description
         
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
End Sub

Private Sub DBCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo2_LostFocus()
On Error GoTo errodtsubgrupi
    With dtsubgrupo.Recordset
    If Len(Trim(dbcombo2)) > 0 Then
           If .RecordCount > 0 Then
           .MoveFirst
           .Find ("DESCRICAO='" & dbcombo2 & "'")
           If .EOF Then
              MsgBox "Não achou"
              dbcombo2 = ""
              TXTFIELDS(10) = ""
              dbcombo2.SetFocus
           Else
              TXTFIELDS(10) = !Codigo
              idsub = !CHAVEUNICA
              'txtFields(12).SetFocus
           End If
           Else
                dbcombo2 = ""
         TXTFIELDS(10) = ""
        TXTFIELDS(12).SetFocus
           End If
    Else
         dbcombo2 = ""
         TXTFIELDS(10) = ""
    End If
    End With
     
 dbcombo2.BackColor = &H80000005
Exit Sub
errodtsubgrupi:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo3_GotFocus()
If Check1.Enabled = True Then
                If Check1.Value = 0 Then
                   dbcombo3.Locked = True
                Else
                   dbcombo3.Locked = False
                End If
                Else
                    dbcombo3.Locked = True
                End If
            dtgrade.Refresh
            dbcombo3.BackColor = &HC0FFFF
 
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
            DBCombo3_LostFocus
        End If
End Sub

Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo3_LostFocus()
On Error GoTo errossds
        With dtgrade.Recordset
            If Len(Trim(dbcombo3)) > 0 Then
             .MoveFirst
            .Find ("DESCRICAO='" & dbcombo3 & "'")
            If .EOF Then
                MsgBox "Não achou"
                dbcombo3 = ""
                TXTFIELDS(12) = ""
                dbcombo3.SetFocus
            Else
                TXTFIELDS(12) = !Codigo
                Text1.SetFocus
                SSTab1.Tab = 2
                tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & Val(CHAVEUNICA) & "'"
                tabeladegrades.Refresh
            End If
            Else
                TXTFIELDS(12) = ""
                Text1.SetFocus
                SSTab1.Tab = 2
                
                tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & Val(CHAVEUNICA) & "'"
                tabeladegrades.Refresh
            End If
        End With
dbcombo3.BackColor = &H80000005
Exit Sub
errossds:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo4_GotFocus()
DBCombo4.BackColor = &HC0FFFF
  
End Sub

Private Sub DBCombo4_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               dbcombo6.SetFocus
            End If
End Sub

Private Sub DBCombo4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo4_LostFocus()
    DBCombo4.BackColor = &H80000005
End Sub

Private Sub dbcombo5_GotFocus()
    dbcombo5.BackColor = &HC0FFFF
End Sub

Private Sub DBCombo5_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Combo1.SetFocus
            End If
End Sub

Private Sub DBCombo5_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo5_LostFocus()
On Error GoTo dkfdkjfd
            With dtNatureza.Recordset
                If .RecordCount > 0 Then
                .MoveFirst
                 .Find ("descricao='" & dbcombo5 & "'")
                 If .EOF And Len(Trim(dbcombo5)) > 0 Then
                    MsgBox "Natureza de Operacação não encontrada", vbExclamation, "Cadastro de Produtos"
                    dbcombo5.SetFocus
                    
                 ElseIf Not .EOF Then
                        dbcombo6 = !Codigo
                        Combo1.SetFocus
                   
                 End If
                 End If
            End With
 
dbcombo5.BackColor = &H80000005
Exit Sub
dkfdkjfd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo6_GotFocus()
    dbcombo6.BackColor = &HC0FFFF
End Sub

Private Sub DBCombo6_KeyPress(KeyAscii As Integer)
On Error GoTo errrosds
            If KeyAscii = 13 Then
               If Len(dbcombo6) > 0 Then
                    With dtNatureza.Recordset
                          If .RecordCount > 0 Then
                             .MoveFirst
                            .Find ("codigo='" & dbcombo6 & "'")
                            If .EOF And Len(Trim(dbcombo6)) > 0 Then
                               MsgBox "Natureza de Operacação não encontrada", vbExclamation, "Cadastro de Produtos"
                               dbcombo6.SetFocus
                            ElseIf Not .EOF Then
                                   dbcombo5 = !descricao
                                  Combo1.SetFocus
                            End If
                          End If
                     End With
                 Else
                     Combo1.SetFocus
                End If
            End If
Exit Sub
errrosds:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo6_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo6_LostFocus()
 
dbcombo6.BackColor = &H80000005

End Sub

Private Sub dbcombo7_GotFocus()
dbcombo7.BackColor = &HC0FFFF
  
End Sub

Private Sub DBCombo7_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               DBCombo4.SetFocus
            End If
            
End Sub

Private Sub DBCombo7_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo7_LostFocus()
            
             On Error GoTo erroicms
             
             With tabaliquotas.Recordset
                .MoveFirst
                .Find ("ICMS=" & Val(dbcombo7))
                If Not tabaliquotas.Recordset.EOF Then
                      Text3 = tabaliquotas.Recordset!Codigo
                End If
               
            End With
             
            dbcombo7.BackColor = &H80000005
            Exit Sub
erroicms:
            MsgBox Err.Description
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBGrid3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBGrid3_OnAddNew()
            data2.Recordset!Codigo = TXTFIELDS(0)
End Sub

Private Sub Form_Activate()
On Error GoTo sjksdjk
            If bAnulaEventoFormActive Then
               bAnulaEventoFormActive = False
               Exit Sub
            End If
            nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

            tabelaativa.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
            tabelaativa.Refresh
            
            With tabelaativa.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    nometabelapadrao = IIf(IsNull(!descricao), "", !descricao)
                    codigotabelapadrao = !CHAVEUNICA
                 Else
                     MsgBox "Loja não possui tabela de preço cadastrada, Antes de iniciar o cadastro, é necessário cria-la", vbInformation, "Cadastro de Produtos"
                     Unload Me
                     Exit Sub
                 End If
            End With
            tabeladegrades.RecordSource = "select * from itensgradeproduto where CODIGO=" & Val(CHAVEUNICA)
            tabeladegrades.Refresh
          
                
            data2.RecordSource = "select  FORNECEPRODUTO.codigo,FORNECEDORES.NOME fornecedor,FORNECEPRODUTO.PRECOCOMPRA ,FORNECEPRODUTO.codigoforn from FORNECEDORES INNER JOIN FORNECEPRODUTO ON FORNECEDORES.IDUNICO = FORNECEPRODUTO.CODIGOFORN where FORNECEPRODUTO.codigo=" & Val(CHAVEUNICA)
            data2.Refresh
            
            If MovProdEst.Situacao = "CD" Then
               cmdAdd_Click
            End If
            If MovProdEst.Situacao = "CS" Then
               datPrimaryrs.Recordset.FindFirst ("codigo='" & MovProdEst.Data1.Recordset!codprod & "'")
               SSTab1.Tab = 3
               gradedeprodutos.SetFocus
            End If
            
            If dtgrade.Recordset.RecordCount > 0 Then
               dtgrade.RecordSource = "SELECT * FROM GRADE WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
               dtgrade.Refresh
            End If
            
            dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
            dtgrupo.Refresh
            
            TABELAPRECO.RecordSource = "select itenstabelapreco.chaveunica,itensgradeproduto.cor ,itensgradeproduto.codbarraint , Tabeladepreco.chaveunica CodigoTabela ,Tabeladepreco.descricao Tabela , itenstabelapreco.precovenda preco from tabeladepreco inner join itenstabelapreco on itenstabelapreco.codigo=tabeladepreco.chaveunica inner join itensgradeproduto on  itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto   where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & ")"
            TABELAPRECO.Refresh
            
            Text4.SelLength = Len(Text4.Text)
            Text4.SetFocus
                
Exit Sub
sjksdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
SSTab1.Tab = 0
End Sub

Private Sub gradedeprodutos_GotFocus()
On Error GoTo errograde
If dtprod1.Recordset.RecordCount > 0 And dtprod1.Recordset.AbsolutePosition > 0 Then
    dtprod1.Recordset.Update
    'dtprod1.Recordset.MoveLast
    
    tabeladegrades.RecordSource = "select * from itensgradeproduto where CODIGO=" & dtprod1.Recordset!CHAVEUNICA & " order by cor,tamanho"
    tabeladegrades.Refresh
    
    With tabeladegrades.Recordset
        
        If .RecordCount = 0 Then
         .AddNew
         !Codigo = dtprod1.Recordset!CHAVEUNICA
         !Loja = Form1.lojaAtual.Recordset!Codigo
         .Update
         If Check1.Value = 0 And Check2.Value = 0 Then
            cCodbarraint = "789" & Repli("0", 9 - Len(Trim(!CHAVEUNICA))) & Trim(Str(!CHAVEUNICA))
            cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
            !codbarraint = cCodbarraint
         End If
         .Update
         tabeladegrades.Refresh
        End If
    End With
End If
Exit Sub
errograde:
MsgBox Err.Description
Resume Next
End Sub


Private Sub gradedeprodutos_HeadClick(ByVal ColIndex As Integer)
On Error GoTo DKFJDKJ
If ColIndex = 2 Then
   If MsgBox("Confirma inserção do codigo de barra interno ?", vbYesNo) = vbYes Then
    cCodbarraint = "789" & Repli("0", 9 - Len(Trim(tabeladegrades.Recordset!CHAVEUNICA))) & Trim(Str(tabeladegrades.Recordset!CHAVEUNICA))
    cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
    tabeladegrades.Recordset!codbarraint = cCodbarraint
    tabeladegrades.Recordset.Update
   End If
End If
Exit Sub
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
On Error GoTo errorsadsad

    If KeyAscii = 13 Then
       gradedeprodutos.SelStart = 0
       gradedeprodutos.SelLength = Len(Trim(gradedeprodutos.SelText))
       SendKeys "{RIGHT}"
    End If
    
    

    If IsNull(tabeladegrades.Recordset!jafeito) = False Then
          
          If gradedeprodutos.Col = 6 Then
             MsgBox "O SALDO ATUAL NÃO PODE SER MODIFICADO NESTA TELA" & vbCr & vbLf & " -> Utilize e tela de Movimentação de ESTOQUE", vbInformation, "Alteração do Saldo Atual"
             
             gradedeprodutos.Col = 6
             KeyAscii = 0
             SendKeys "{RIGHT}"
             Exit Sub
          End If
          If gradedeprodutos.Col = 5 Then
             MsgBox "Não pode modificar o preço neste módulo"
             
             gradedeprodutos.Col = 5
             KeyAscii = 0
             SendKeys "{RIGHT}"
             Exit Sub
          End If
       End If
       
  If gradedeprodutos.Col = 5 Then
  
  If KeyAscii = 13 Then

      
               If MsgBox("Deseja repetir o PREÇO DE VENDA.", vbYesNo, "Cadastro de Produtos") = vbYes Then
                   
                  If tabeladegrades.Recordset.RecordCount > 0 Then
                       
                    nPreco = tabeladegrades.Recordset!precovenda
                    
                    With tabeladegrades.Recordset
                       ' .MoveLast
                        
                        While Not .EOF
                              !precovenda = nPreco
                               
                              .MoveNext
                        Wend
                        .MoveFirst
                    End With
                    
                  End If
                  
               End If
               SendKeys "{RIGHT}"
               
            End If
 End If
 Exit Sub
 
errorsadsad:
 MsgBox Err.Description
 
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub gradedeprodutos_OnAddNew()
On Error GoTo errofim
            With tabeladegrades.Recordset
                  !Codigo = dtprod1.Recordset!CHAVEUNICA
                  '.Update
                  '.Requery
            End With
            Exit Sub
errofim:
            MsgBox Err.Description
End Sub

Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.BackColor = &HC0FFFF
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SendKeys "{TAB}"
End If

End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
MaskEdBox1.BackColor = &H80000005
If Not IsDate(MaskEdBox1) Then MaskEdBox1 = Date
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
              SendKeys "{TAB}"
            End If
End Sub

Private Sub MaskEdBox2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox2_LostFocus()
If Len(Trim(MaskEdBox2)) = 0 Then
      MaskEdBox2 = 0
  End If
End Sub

Private Sub MaskEdBox3_GotFocus()
    MaskEdBox3.BackColor = &HC0FFFF
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                SendKeys "{TAB}"
            End If
End Sub

Private Sub MaskEdBox3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox3_LostFocus()
 
  MaskEdBox3.BackColor = &H80000005
  If Len(Trim(MaskEdBox3)) = 0 Then
      MaskEdBox3 = 0
  End If
End Sub

Private Sub MaskEdBox4_GotFocus()
    
    MaskEdBox4.BackColor = &HC0FFFF

End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               SendKeys "{TAB}"
            End If
End Sub

Private Sub MaskEdBox4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox4_LostFocus()
 
MaskEdBox4.BackColor = &H80000005
If Len(Trim(MaskEdBox4)) = 0 Then
      MaskEdBox4 = 0
  End If

End Sub

Private Sub MaskEdBox8_GotFocus()
    MaskEdBox8.BackColor = &HC0FFFF
End Sub

Private Sub MaskEdBox8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       SendKeys "{TAB}"
    End If
End Sub

Private Sub MaskEdBox8_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox8_LostFocus()
    MaskEdBox8.BackColor = &H80000005
    
    If Len(Trim(MaskEdBox8)) = 0 Then
      MaskEdBox8 = 0
  End If
End Sub

Private Sub nbn_GotFocus()
    nbn.BackColor = &HC0FFFF
End Sub

Private Sub nbn_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub nbn_LostFocus()

nbn.BackColor = &H80000005
End Sub

Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo erronome
    If KeyCode = 13 And Len(Trim(Nome)) > 0 Then
       With dtprod1.Recordset
            dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE CODIGO=" & Val(Nome) & " and loja =" & Form1.lojaAtual.Recordset!Codigo
            dtprod1.Refresh
       End With
    ElseIf KeyCode = vbKeyUp Then
        Text6.SelLength = Len(Text6.Text)
        Text6.SetFocus
    ElseIf KeyCode = vbKeyDown Then
        Text7.SelLength = Len(Text7.Text)
        Text7.SetFocus
    Else
        Atalhos KeyCode, Shift
    End If
Exit Sub
erronome:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Option1_Click()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoicms = 0
                 .Update
            End With
End Sub

Private Sub Option1_GotFocus()
  With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoicms = 0
                 .Update
            End With
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Option2.SetFocus
            End If
End Sub

Private Sub Option1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option2_Click()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoicms = 1
                 .Update
            End With
            
End Sub

Private Sub Option2_GotFocus()
  With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoicms = 1
                 .Update
            End With
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
           If KeyAscii = 13 Then
                Option3.SetFocus
            End If
End Sub

Private Sub Option2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub OPTION2_LostFocus()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoicms = 2
                 .Update
            End With
End Sub

Private Sub Option3_Click()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoicms = 2
                 .Update
            End With

End Sub

Private Sub OPTION3_GotFocus()
  With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoicms = 2
                 .Update
            End With
End Sub

Private Sub OPTION3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Option4.SetFocus
            End If
End Sub

Private Sub OPTION3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub


Private Sub Option4_Click()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 0
                 .Update
            End With
End Sub

Private Sub OPTION4_GotFocus()
 With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 0
                 .Update
            End With
End Sub

Private Sub OPTION4_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Option5.SetFocus
            End If
End Sub

Private Sub OPTION4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option5_Click()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 1
                 .Update
            End With
End Sub

Private Sub Option5_GotFocus()
 With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 1
                 .Update
            End With
End Sub

Private Sub OPTION5_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Option7.SetFocus
            End If
End Sub

Private Sub OPTION5_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option7_Click()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 2
                 .Update
            End With
End Sub

Private Sub OPTION7_GotFocus()
 With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 2
                 .Update
            End With
End Sub

Private Sub OPTION7_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Option8.SetFocus
            End If
End Sub

Private Sub OPTION7_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option8_Click()
            With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 3
                .Update
            End With
End Sub

Private Sub OPTION8_GotFocus()
 With datPrimaryrs.Recordset
                 .Edit
                 !tributaçãoipi = 3
                 .Update
            End With
End Sub

Private Sub OPTION8_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               dbcombo7.SetFocus
            End If
            
End Sub

Private Sub OPTION8_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub


Private Sub nometabelapadrao_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub pipi_GotFocus()
pipi.BackColor = &HC0FFFF
End Sub

Private Sub pipi_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub pipi_LostFocus()
 
pipi.BackColor = &H80000005

End Sub

Private Sub retorno_GotFocus()
        gradedeprodutos.SetFocus
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    If SSTab1.Tab = 4 Then
        DataGrid3.SetFocus
    ElseIf SSTab1.Tab = 5 Then
        DataGrid2.SetFocus
    End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = 13 Then
           Text2.SetFocus
        End If
        Atalhos KeyCode, Shift
End Sub

Private Sub Text1_LostFocus()
    Text1.BackColor = &H80000005
End Sub

Private Sub Text2_GotFocus()
Text2.BackColor = &HC0FFFF
 
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        dbcombo7.SetFocus
    End If
    Atalhos KeyCode, Shift
End Sub

Private Sub Text2_LostFocus()
 Text2.BackColor = &H80000005
End Sub

Private Sub Text4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext4
    If KeyCode = 13 And Len(Trim(Text4)) > 0 Then
        teste.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODBARRAFORN ='" & Trim(Text4) & "' and loja =" & Form1.lojaAtual.Recordset!Codigo
        teste.Refresh
        With teste.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
             nCodigo = !Codigo
             dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigo
             dtprod1.Refresh
        Else
             MsgBox "Codigo de Barra do Fornecedor digitado não encontrado", vbInformation, "Procurar Codigo de Barra"
             Text4 = ""
        End If
        End With
    ElseIf KeyCode = vbKeyUp Then
        Text7.SetFocus
    ElseIf KeyCode = vbKeyDown Then
        Text5.SetFocus
    Else
        Atalhos KeyCode, Shift
    End If
Exit Sub
errotext4:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text5_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext5
            
    If KeyCode = 13 And Len(Trim(Text5)) > 0 Then
              teste.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODBARRAint ='" & Trim(Text5) & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
               teste.Refresh
            With teste.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                     nCodigo = !Codigo
                     dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigo
                     dtprod1.Refresh
                Else
                     MsgBox "Codigo de Barra Interno digitado não encontrado", vbInformation, "Procurar Codigo de Barra"
                End If
            End With
    ElseIf KeyCode = vbKeyUp Then
        Text4.SetFocus
    ElseIf KeyCode = vbKeyDown Then
        Text6.SetFocus
    Else
        Atalhos KeyCode, Shift
    End If
    
Exit Sub
errotext5:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text6_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext5
            
    If KeyCode = 13 And Len(Trim(Text6)) > 0 Then
           teste.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE referencia ='" & Trim(Text6) & "' and  loja=" & Form1.lojaAtual.Recordset!Codigo
               teste.Refresh
            With teste.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                     nCodigo = !Codigo
                     dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigo
                     dtprod1.Refresh
                Else
                     MsgBox "Referencia digitada não encontrada", vbInformation, "Procurar Referencia"
                End If
            End With
    ElseIf KeyCode = vbKeyUp Then
        Text5.SetFocus
    ElseIf KeyCode = vbKeyDown Then
        Nome.SetFocus
    Else
        Atalhos KeyCode, Shift
    End If
            
Exit Sub
errotext5:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Text7_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext7
    
    If KeyCode = vbKeyUp Then
        Nome.SetFocus
    ElseIf KeyCode = vbKeyDown Then
        Text9.SetFocus
    ElseIf KeyCode > 32 And Len(Trim(Text7)) > 0 Then
       With dtprod1.Recordset
                 dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE nome like '" & Text7 & "%' and loja = " & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                 dtprod1.Refresh
       End With
 
    Else
        Atalhos KeyCode, Shift
    End If
Exit Sub
errotext7:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
On Error GoTo errotext7
    If KeyAscii = 13 And Len(Trim(Text9)) > 0 Then
       With dtprod1.Recordset
                 dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica in (select itensgradeproduto.codigo from itensgradeproduto inner join itensgradeproduto_busca_extra ON itensgradeproduto_busca_extra.CODIGO_GRADE=itensgradeproduto.CHAVEUNICA where itensgradeproduto_busca_extra.codigo='" & Text9 & "') and loja = " & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                 dtprod1.Refresh
       End With
       
       If dtprod1.Recordset.RecordCount > 0 Then
           bAnulaEventoFormActive = True
           RefAdicionais.lblNome = TXTFIELDS(1)
           RefAdicionais.cRefAdicional = Text9
           RefAdicionais.nIdGrade = tabeladegrades.Recordset!CHAVEUNICA
           RefAdicionais.Show 1
       Else
           MsgBox "Referencia adicional não localizada !!!!", vbInformation
       End If
       KeyAscii = 0
    End If
Exit Sub
errotext7:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Text9_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext7
    
    If KeyCode = vbKeyUp Then
        Text7.SetFocus
    ElseIf KeyCode = vbKeyDown Then
        DataGrid1.SetFocus
    Else
        Atalhos KeyCode, Shift
    End If
Exit Sub
errotext7:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodBalanca_Change()
On Error GoTo Erro

    If Len(txCodBalanca.Text) > 6 Then
        MsgBox "O código de leitura para balanças deve ter no máximo 6 dígitos.", vbInformation, "DinnamuS - Estoque"
        txCodBalanca.SelLength = Len(txCodBalanca.Text)
        txCodBalanca.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodBalanca_GotFocus()
pipi.BackColor = &HC0FFFF
End Sub

Private Sub txCodBalanca_KeyPress(KeyAscii As Integer)
On Error GoTo Erro

    If KeyAscii = 13 Then
       gradedeprodutos.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodBalanca_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub txCodBalanca_LostFocus()
pipi.BackColor = &H80000005
End Sub

Private Sub btGeraCodBalanca_Click()
On Error GoTo Erro

    txCodBalanca.Text = ""
    If Len(TXTFIELDS(0).Text) > 0 Then
        txCodBalanca.Text = Padl(TXTFIELDS(0).Text, 6, "0")
        gradedeprodutos.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btGeraCodBalanca_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
On Error GoTo dkdfjkfd
            If Index = 8 Then
                dtgrupo.Refresh
            End If
            If Index = 6 Then
                dtfabricante.Refresh
            End If
            If Index = 4 And Len(Trim(TXTFIELDS(4))) = 0 Then
                TXTFIELDS(4) = TXTFIELDS(1)
            End If
            TXTFIELDS(Index).BackColor = &HC0FFFF
            
            If Index = 10 Then
               If Len(Trim(TXTFIELDS(8))) > 0 Then
                  dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE CODIGO=" & TXTFIELDS(8) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
                  dtgrupo.Refresh
                  If Not dtgrupo.Recordset.EOF Then
                     dtsubgrupo.RecordSource = "select * from subgrupo where CODGRUPO=" & dtgrupo.Recordset!CHAVEUNICA & " order by descricao"
                     dtsubgrupo.Refresh
                  End If
                 dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
                 dtgrupo.Refresh
                End If
            End If
            If Index = 12 Then
                If Check1.Enabled = True Then
                If Check1.Value = 0 Then
                   TXTFIELDS(12).Locked = True
                Else
                   TXTFIELDS(12).Locked = False
                End If
                Else
                    TXTFIELDS(12).Locked = True
                End If
                dtgrade.RecordSource = "SELECT * FROM GRADE WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
                dtgrade.Refresh
            End If
            
Exit Sub
dkdfjkfd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    
  '  Atalhos KeyCode, Shift
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo erorsdsjak
           If KeyAscii = 13 Then
           Select Case Index
                  Case 6
                       If Len(TXTFIELDS(6)) > 0 Then
                          dtfabricante.RecordSource = "SELECT * FROM fabricante WHERE  codigo=" & Val(TXTFIELDS(6)) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                          dtfabricante.Refresh
                          With dtfabricante.Recordset
                               If .RecordCount = 0 Then
                                  MsgBox "Fabricante não cadastrado!!!", vbCritical, "Busca do Fabricante"
                                  TXTFIELDS(6).SetFocus
                               Else
                                    DataCombo1 = !Nome
                                    DataCombo1.SetFocus
                               End If
                           End With
                           dtfabricante.RecordSource = "SELECT * FROM fabricante WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY nome"
                           dtfabricante.Refresh
                        Else
                           DataCombo1 = ""
                           'dbcombo1.SetFocus
                        End If
                  
                  Case 8
                       If Len(TXTFIELDS(8)) > 0 Then
                          dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE  codigo=" & Val(TXTFIELDS(8)) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
                          dtgrupo.Refresh
                          With dtgrupo.Recordset
                               If .RecordCount = 0 Then
                                  MsgBox "Grupo não cadastrado!!!", vbCritical, "Busca do Grupo"
                                  TXTFIELDS(8).SetFocus
                               Else
                                   dbcombo1 = !descricao
                                   dbcombo1.SetFocus
                               End If
                           End With
                           dtgrupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY DESCRICAO"
                           dtgrupo.Refresh
                        Else
                           dbcombo1 = ""
                           'dbcombo1.SetFocus
                        End If
                  Case 10
                            If Len(TXTFIELDS(10)) > 0 Then
                            With dtsubgrupo.Recordset
                            .MoveFirst
                            .Find ("codigo='" & TXTFIELDS(10) & "'")
                            If .EOF Then
                               
                               MsgBox "Sub-Grupo não cadastrado!!!", vbCritical, "Busca do Sub-Grupo"
                               
                               dbcombo2 = ""
                               TXTFIELDS(10) = ""
                               TXTFIELDS(10).SetFocus
                            Else
                               dbcombo2 = !descricao
                               idsub = !CHAVEUNICA
                               dbcombo2.SetFocus
                            End If
                            End With
                            Else
                               
                               TXTFIELDS(10) = ""
                            '   dbcombo2.SetFocus
                            End If
                       
                  Case 12
                            If Len(TXTFIELDS(12)) > 0 Then
                             With dtgrade.Recordset
                             If .RecordCount > 0 Then
                             .MoveFirst
                             .Find ("codigo='" & TXTFIELDS(12) & "'")
                            
                            If .EOF Then
                               MsgBox "Grade não cadastrado!!!", vbCritical, "Busca da Grade"
                               TXTFIELDS(12).SetFocus
                               TXTFIELDS(12) = ""
                               dbcombo3 = ""
                            Else
                               dbcombo3 = !descricao
                               dbcombo3.SetFocus
                            End If
                            End If
                            End With
                            Else
                             '   dbcombo3.SetFocus
                                dbcombo3 = ""
                            End If
                  Case 13
                       
End Select
SendKeys "{TAB}"
End If
Exit Sub
erorsdsjak:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub txtFields_LostFocus(Index As Integer)
TXTFIELDS(Index).BackColor = &HFFFFFF
If Index = 3 Or Index = 5 Or Index = 7 Then
   If Len(Trim(TXTFIELDS(Index))) = 0 Then
      TXTFIELDS(Index) = 0
   End If
End If
End Sub
