VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form MudarDesconto 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Módulo de Promoções"
   ClientHeight    =   8820
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8430
   Icon            =   "MudarDesconto.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8820
   ScaleWidth      =   8430
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      Height          =   315
      Left            =   1470
      TabIndex        =   37
      Top             =   7560
      Width           =   495
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   2490
      Left            =   120
      TabIndex        =   26
      Top             =   840
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   4392
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Localizar Produto Específico"
      TabPicture(0)   =   "MudarDesconto.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame4"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Selecionar Produtos"
      TabPicture(1)   =   "MudarDesconto.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1"
      Tab(1).Control(1)=   "Frame5"
      Tab(1).Control(2)=   "Frame6"
      Tab(1).Control(3)=   "Frame7"
      Tab(1).Control(4)=   "Command6"
      Tab(1).ControlCount=   5
      Begin VB.CommandButton Command6 
         Caption         =   "&Aplicar Desconto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   -68775
         TabIndex        =   33
         Top             =   1155
         Width           =   1740
      End
      Begin VB.Frame Frame7 
         Caption         =   "Fornecedor"
         Height          =   630
         Left            =   -74865
         TabIndex        =   36
         Top             =   1695
         Width           =   5955
         Begin MSDataListLib.DataCombo dcFornecedor 
            Height          =   315
            Left            =   195
            TabIndex        =   32
            Top             =   210
            Width           =   5535
            _ExtentX        =   9763
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Fabricante"
         Height          =   630
         Left            =   -74865
         TabIndex        =   35
         Top             =   1050
         Width           =   5955
         Begin MSDataListLib.DataCombo dcFabricante 
            Height          =   315
            Left            =   195
            TabIndex        =   31
            Top             =   210
            Width           =   5535
            _ExtentX        =   9763
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Sub-Grupo"
         Height          =   630
         Left            =   -70845
         TabIndex        =   34
         Top             =   420
         Width           =   3915
         Begin MSDataListLib.DataCombo dcSubgrupo 
            Height          =   315
            Left            =   195
            TabIndex        =   30
            Top             =   210
            Width           =   3600
            _ExtentX        =   6350
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Grupo"
         Height          =   630
         Left            =   -74880
         TabIndex        =   28
         Top             =   420
         Width           =   3885
         Begin MSDataListLib.DataCombo dcGrupo 
            Height          =   315
            Left            =   195
            TabIndex        =   29
            Top             =   210
            Width           =   3465
            _ExtentX        =   6112
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Produto"
         Height          =   640
         Left            =   135
         TabIndex        =   27
         Top             =   1005
         Width           =   7935
         Begin VB.TextBox CodigoProduto 
            Height          =   300
            Left            =   120
            TabIndex        =   7
            Top             =   240
            Width           =   7575
         End
      End
   End
   Begin VB.TextBox CODSUBGRUPO 
      Height          =   315
      Left            =   5160
      TabIndex        =   21
      Top             =   7120
      Width           =   495
   End
   Begin VB.TextBox CODGRUPO 
      Height          =   315
      Left            =   1035
      TabIndex        =   20
      Top             =   7120
      Width           =   495
   End
   Begin VB.OptionButton optTodos 
      BackColor       =   &H00404040&
      Caption         =   "Todos os produtos cadastrados"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   3600
      TabIndex        =   19
      Top             =   6840
      Width           =   3135
   End
   Begin VB.OptionButton optPromocao 
      BackColor       =   &H00404040&
      Caption         =   "Apenas produtos em promoção"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   360
      TabIndex        =   18
      Top             =   6840
      Width           =   3135
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00D8D8D8&
      Caption         =   "Gerar Arquivo de Sincronismo"
      Height          =   345
      Left            =   360
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   8160
      Width           =   2565
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00D8D8D8&
      Caption         =   "Ler Arquivo de Sincronismo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   5520
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   8160
      Width           =   2565
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00D8D8D8&
      Caption         =   "&Fechar"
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
      Left            =   6275
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   5805
      Width           =   2020
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDECEE&
      Caption         =   "Desconto"
      Height          =   640
      Left            =   4080
      TabIndex        =   10
      Top             =   120
      Width           =   2535
      Begin MSMask.MaskEdBox perc 
         Height          =   300
         Left            =   1200
         TabIndex        =   6
         Top             =   240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Percentual:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   11
         Top             =   278
         Width           =   975
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Período da Promoção"
      Height          =   640
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   3855
      Begin MSMask.MaskEdBox de 
         Height          =   300
         Left            =   600
         TabIndex        =   4
         Top             =   255
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox ate 
         Height          =   300
         Left            =   2400
         TabIndex        =   5
         Top             =   255
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "De:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   9
         Top             =   293
         Width           =   270
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "à:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2160
         TabIndex        =   8
         Top             =   293
         Width           =   150
      End
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00D8D8D8&
      Caption         =   "&Remover Toda Relação"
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
      Left            =   2355
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5805
      Width           =   2235
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00D8D8D8&
      Caption         =   "&Remover item da Relação"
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
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5805
      Width           =   2235
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "MudarDesconto.frx":1D32
      Height          =   2460
      Left            =   120
      TabIndex        =   0
      Top             =   3345
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   4339
      _Version        =   393216
      BackColor       =   16231293
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Codigo"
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
         DataField       =   "DescPermitido"
         Caption         =   "Desconto"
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
         DataField       =   "DescPermitidoDe"
         Caption         =   "De"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "DescPermitidoA"
         Caption         =   "Até"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3690,142
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1154,835
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   360
      Top             =   3960
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   330
      Left            =   360
      Top             =   4680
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc ListaDeProdutos 
      Height          =   330
      Left            =   405
      Top             =   4320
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
      RecordSource    =   "select Codigo,Nome from cadproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc GRADEPRODUTOS 
      Height          =   330
      Left            =   360
      Top             =   5040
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
      RecordSource    =   "select * from ITENSGRADEPRODUTO where codigo=null"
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
   Begin MSComctlLib.ProgressBar Progresso1 
      Height          =   345
      Left            =   3120
      TabIndex        =   14
      Top             =   8160
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   609
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin MSDataListLib.DataCombo grupoatual 
      Bindings        =   "MudarDesconto.frx":1D49
      Height          =   315
      Left            =   1530
      TabIndex        =   22
      Top             =   7125
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "MudarDesconto.frx":1D5D
      Height          =   315
      Left            =   5655
      TabIndex        =   23
      Top             =   7125
      Width           =   2445
      _ExtentX        =   4313
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Grupo 
      Height          =   330
      Left            =   2760
      Top             =   3360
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
   Begin MSAdodcLib.Adodc subgrupo 
      Height          =   330
      Left            =   3960
      Top             =   3600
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
   Begin MSDataListLib.DataCombo DataCombo2 
      Bindings        =   "MudarDesconto.frx":1D74
      Height          =   315
      Left            =   1965
      TabIndex        =   38
      Top             =   7560
      Width           =   2445
      _ExtentX        =   4313
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fabricante:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   0
      Left            =   390
      TabIndex        =   39
      Top             =   7620
      Width           =   900
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Sincronizar Preços e Promoções com Lojas da Rede"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   120
      TabIndex        =   13
      Top             =   6360
      Width           =   8175
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Grupo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   3
      Left            =   360
      TabIndex        =   25
      Top             =   7185
      Width           =   555
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Grupo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   4
      Left            =   4080
      TabIndex        =   24
      Top             =   7185
      Width           =   915
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2130
      Left            =   120
      TabIndex        =   17
      Top             =   6600
      Width           =   8175
   End
End
Attribute VB_Name = "MudarDesconto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bAnulaFormActivate  As Boolean
Private dDaoConnDinnamus As New DAO_DinnamuS.conexao
Private Sub ate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(ate) Then
       MsgBox "Data digitada invalida!!!", vbInformation
       KeyAscii = 0
    
   End If
End If
End Sub

Private Sub ate_LostFocus()
On Error GoTo skdjskdjk
    If IsDate(de) And IsDate(ate) Then
       PRODUTOS.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & RetornaCodigoLojaMatriz & " and PermitirDesconto=1  order by codigo"
       PRODUTOS.Refresh
    End If
Exit Sub
skdjskdjk:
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

Private Sub CodigoProduto_KeyPress(KeyAscii As Integer)
On Error GoTo skdjskdjsdk
Me.KeyPreview = False
If KeyAscii = 13 Then
   
    If Trim(CodigoProduto) Like "*#*" And InStr(1, CodigoProduto, " ") = 0 Then
          GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto WHERE REFERENCIA ='" & CodigoProduto & "' AND loja=" & RetornaCodigoLojaMatriz
          GRADEPRODUTOS.Refresh
          If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
              GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto WHERE CODBARRAINT ='" & Val(CodigoProduto) & "' AND loja=" & RetornaCodigoLojaMatriz
              GRADEPRODUTOS.Refresh
              If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                 GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto WHERE CODBARRAFORN ='" & CodigoProduto & "' AND loja=" & RetornaCodigoLojaMatriz
                 GRADEPRODUTOS.Refresh
                  If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                      If Len(Trim(CodigoProduto)) < 10 Then
                          ListaDeProdutos.RecordSource = "select * from cadproduto where loja=" & RetornaCodigoLojaMatriz & " and codigo=" & Val(CodigoProduto)
                          ListaDeProdutos.Refresh
                          If ListaDeProdutos.Recordset.RecordCount = 0 Then
                                MsgBox "Produto não Localizado", vbCritical, "DinnamuS - Cadastro de Produtos"
                                Exit Sub
                          End If
                          If ListaDeProdutos.Recordset!bloqueado = True Then
                                MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                Exit Sub
                          End If
                      End If
                  End If
              End If
          End If
          If GRADEPRODUTOS.Recordset.AbsolutePosition > 0 Then
             ListaDeProdutos.RecordSource = "select * from CadProduto where CHAVEUNICA=" & GRADEPRODUTOS.Recordset!codigo
          End If
          ListaDeProdutos.Refresh
          CodigoProduto.Text = ListaDeProdutos.Recordset!Nome
          
    ElseIf Len(Trim(CodigoProduto)) > 10 Then
       ListaDeProdutos.RecordSource = "select * from CadProduto where nome like '" & CodigoProduto & "' and loja=" & RetornaCodigoLojaMatriz & " order by nome"
       ListaDeProdutos.Refresh
       If ListaDeProdutos.Recordset.RecordCount = 0 Then
          faznoInicio = 1
          SeleMovEst.Text1.Text = CodigoProduto
          SeleMovEst.FormConsulta = "Promoção"
          SeleMovEst.Show 1
          CodigoProduto.SetFocus
          CodigoProduto.SelLength = Len(CodigoProduto)
          Exit Sub
       End If
    Else
       faznoInicio = 1
       SeleMovEst.Text1.Text = CodigoProduto
       SeleMovEst.FormConsulta = "Promoção"
       bAnulaFormActivate = True
       SeleMovEst.Show 1
       CodigoProduto.SetFocus
       CodigoProduto.SelLength = Len(CodigoProduto)
       Exit Sub
   End If
   If Not IsNumeric(perc) Then
      MsgBox "Informe um percentual valido!!!", vbInformation
      Exit Sub
   End If
   With ListaDeProdutos.Recordset
        nCodigo = !codigo
        With PRODUTOS.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
             End If
             
             .Find ("codigo=" & ListaDeProdutos.Recordset!codigo)
             If Not .EOF Then
                MsgBox "Produto ja foi lancado Nesta Promoção!!!", vbInformation
                CodigoProduto = ""
                Exit Sub
             End If
        End With
        
        !PermitirDesconto = True
        !DescPermitido = perc
        !DescPermitidoDe = de
        !DescPermitidoa = ate
        CodigoProduto = ""
        .Update
        .MoveLast
        PRODUTOS.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & RetornaCodigoLojaMatriz & " and PermitirDesconto=1" & " order by codigo"
        PRODUTOS.Refresh
        PRODUTOS.Recordset.MoveLast
        ListaDeProdutos.RecordSource = "select codigo,nome from cadproduto where loja=" & RetornaCodigoLojaMatriz & " order by nome"
        ListaDeProdutos.Refresh
        
   End With

End If
 
Exit Sub
skdjskdjsdk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub CODSUBGRUPO_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !CHAVEUNICA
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

Private Sub CODSUBGRUPO_KeyPress(KeyAscii As Integer)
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
                    Command3.SetFocus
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

Private Sub Command1_Click()
On Error GoTo askdjaskdj
 With PRODUTOS.Recordset
      If MsgBox("Confirma a remoção deste item da relação ?", vbYesNo + vbCritical, "Remoção de Item") = vbYes Then
      If .AbsolutePosition > 0 Then
         !DescPermitidoDe = "01/01/01"
         !DescPermitidoa = "01/01/01"
         !PermitirDesconto = 0
         !DescPermitido = 0
         .Update
         PRODUTOS.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & RetornaCodigoLojaMatriz & " and PermitirDesconto=1" & " order by codigo"
         PRODUTOS.Refresh
         .MoveLast
      End If
      
      End If
 End With
 


Exit Sub
askdjaskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo askdjaskdj
 With PRODUTOS.Recordset
        
      If MsgBox("Confirma a remoção de TODOS OS ITENS da relação ?", vbYesNo + vbCritical, "Remoção de Item") = vbYes Then
        
      If .AbsolutePosition > 0 Then
         .MoveFirst
         While Not .EOF
                  !DescPermitidoDe = "01/01/01"
                  !DescPermitidoa = "01/01/01"
                  !PermitirDesconto = 0
                  !DescPermitido = 0
                  .Update
                  .MoveNext
         Wend
         PRODUTOS.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & RetornaCodigoLojaMatriz & " and PermitirDesconto=1" & " order by codigo"
         PRODUTOS.Refresh
      End If
      
      End If
 End With
 


Exit Sub
askdjaskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_Click()
On Error GoTo kdjdkfj
If MsgBox("Favor Inserir o DISQUETE NO DRIVE  , para iniciar o procedimento de CRIAÇÃO DO ARQUIVO DE SINCRONISMO", vbYesNo + vbInformation, "Gerar Arquivo") = vbYes Then
    CriaArquivo
End If
Exit Sub
kdjdkfj:
MsgBox Err.Description
Resume Next
End Sub
Function CriaArquivo()
On Error GoTo dkfjdkfjk
If optPromocao.Value = True Then
    PRODUTOS.RecordSource = "SELECT * FROM CADPRODUTO WHERE LOJA=" & RetornaCodigoLojaMatriz & " AND PermitirDesconto = 1" & IIf(Val(CODGRUPO) = 0, " ", " AND grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND subgrupo=" & CODSUBGRUPO)
    PRODUTOS.Refresh
ElseIf optTodos.Value = True Then
    PRODUTOS.RecordSource = "SELECT * FROM CADPRODUTO WHERE LOJA=" & RetornaCodigoLojaMatriz & IIf(Val(CODGRUPO) = 0, " ", " AND grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND subgrupo=" & CODSUBGRUPO)
    PRODUTOS.Refresh
End If
With PRODUTOS.Recordset
     If .RecordCount > 0 Then
        nIdentificador = CriarArquivo("a:\Promocao.din")
        If nIdentificador = 0 Then
           MsgBox "Ocorreu um erro durante o PROCESSO DE GERAÇÃO DO ARQUIVO. Favor repetir o processo novamente !!!!", vbInformation, "Erro na Geração do Arquivo"
           Exit Function
        End If
        .MoveLast
        Progresso1.Max = .RecordCount
        Progresso1.Value = 1
        .MoveFirst
        
        While Not .EOF
                tabeladepreco.RecordSource = "select * from itenstabelapreco  where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto inner join  cadproduto on itensgradeproduto.codigo=cadproduto.chaveunica where cadproduto.codigo=" & PRODUTOS.Recordset!codigo & " and cadproduto.loja=" & PRODUTOS.Recordset!loja & ")"
                tabeladepreco.Refresh
                nPrecoVenda = 0
                If tabeladepreco.Recordset.RecordCount > 0 Then
                   nPrecoVenda = tabeladepreco.Recordset!precovenda
                End If
                cLinha = Trim(Str(PRODUTOS.Recordset!loja)) & ";" & Trim(PRODUTOS.Recordset!codigo) & ";" & IIf(IsNull(PRODUTOS.Recordset!PermitirDesconto), "False", PRODUTOS.Recordset!PermitirDesconto) & ";" & IIf(IsNull(PRODUTOS.Recordset!DescPermitidoDe), "", Trim(Format(PRODUTOS.Recordset!DescPermitidoDe, "DD/MM/YYYY"))) & ";" & IIf(IsNull(PRODUTOS.Recordset!DescPermitidoa), "", Trim(Format(PRODUTOS.Recordset!DescPermitidoa, "DD/MM/YYYY"))) & ";" & nPrecoVenda & ";" & IIf(IsNull(PRODUTOS.Recordset!DescPermitido), "0", PRODUTOS.Recordset!DescPermitido)
                nRet = GravaLinhaNoArquivo(nIdentificador, cLinha & vbCrLf)
                .MoveNext
                If Progresso1.Value + 1 <= Progresso1.Max Then
                    Progresso1.Value = Progresso1.Value + 1
                End If
        Wend
        Close #nIdentificador
        MsgBox "Arquivo Gerado com sucesso !!!!!", vbInformation
        'Unload Me
     Else
        MsgBox "Não existem nenhuma promoção disponível", vbInformation, "Erro"
     End If
End With

Exit Function
dkfjdkfjk:
MsgBox "Ocorreu um erro durante o PROCESSO DE GERAÇÃO DO ARQUIVO. Favor repetir o processo novamente !!!!", vbInformation, "Erro na Geração do Arquivo"
Resume Next
End Function
Function LerdoArquivoPromocao()
On Error GoTo dkfjdkfjk

With PRODUTOS.Recordset
     
        nArquivoLivre = FreeFile
        Open "a:\promocao.din" For Input As #nArquivoLivre
        cConteudoDoArquivo = ""
        cLetra = " "
        i = 1
        
        While Not EOF(nArquivoLivre)
             Line Input #nArquivoLivre, cLetra
             aDados = Split(cLetra, ";")
             PRODUTOS.RecordSource = "select * from cadproduto where loja= " & aDados(0) & " And codigo = " & aDados(1)
             PRODUTOS.Refresh
             With PRODUTOS.Recordset
                  If .RecordCount > 0 Then
                     If Len(aDados(2)) > 0 Then
                        If Len(aDados(2)) > 0 Then
                           !PermitirDesconto = Len(aDados(2))
                        Else
                           !PermitirDesconto = False
                        End If
                        If Len((aDados(3))) > 0 Then
                           !DescPermitidoDe = CDate(aDados(3))
                        End If
                        If Len((aDados(4))) > 0 Then
                           !DescPermitidoa = CDate(aDados(4))
                        End If
                         If Len((aDados(6))) > 0 Then
                           !DescPermitido = aDados(6)
                        End If
                        tabeladepreco.RecordSource = "select * from itenstabelapreco  where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto inner join  cadproduto on itensgradeproduto.codigo=cadproduto.chaveunica where cadproduto.codigo=" & aDados(1) & " and cadproduto.loja=" & aDados(0) & ")"
                        tabeladepreco.Refresh
                        With tabeladepreco.Recordset
                            If .RecordCount > 0 Then
                                !precovenda = CCur(aDados(5))
                                .Update
                            End If
                        End With
                        If i = 1 And IsDate(aDados(3)) Then
                           de.Mask = ""
                           de = aDados(3)
                           de.Mask = "99/99/9999"
                           ate.Mask = ""
                           ate = aDados(4)
                           ate.Mask = "99/99/9999"
                           i = i + 1
                        End If
                        .Update
                     End If
                  End If
             End With
        Wend
        PRODUTOS.RecordSource = "select * from cadproduto where PermitirDesconto = 1 AND loja=" & RetornaCodigoLojaMatriz & " order by codigo"
        PRODUTOS.Refresh
        Close #nArquivoLivre
        MsgBox "Arquivo Recebido com sucesso !!!", vbInformation, "DinnamuS - Receber Produtos"
        MsgBox "Todos os produtos tiveram seus PREÇOS  e seus DESCONTOS atualizados.", vbInformation, "DinnamuS - Receber Produtos"
End With
 




Exit Function
dkfjdkfjk:
MsgBox Err.Description
MsgBox "Ocorreu um erro durante o PROCESSO DE LEITURA DO ARQUIVO. Favor repetir o processo novamente !!!!", vbInformation, "Erro na Leitura do Arquivo"

Resume Next
End Function

Private Sub Command4_Click()
On Error GoTo kdjdkfj
If MsgBox("Favor Inserir o DISQUETE NO DRIVE  , para iniciar o procedimento de LEITURA DO ARQUIVO DE SINCRONISMO", vbYesNo + vbInformation, "Ler Arquivo") = vbYes Then
    LerdoArquivoPromocao
    
End If
Exit Sub
kdjdkfj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command5_Click()
    Unload Me
End Sub

Private Sub Command6_Click()
On Error GoTo skjdskjk

If Not IsNumeric(dcGrupo.BoundText) And dcGrupo <> "<< Todos >>" Then
   MsgBox "Informe um grupo válido", vbInformation
   Exit Sub
End If
If Not IsNumeric(dcSubgrupo.BoundText) And dcSubgrupo <> "<< Todos >>" Then
   MsgBox "Informe um subgrupo válido", vbInformation
   Exit Sub
End If

If Not IsNumeric(dcFabricante.BoundText) And dcFabricante <> "<< Todos >>" Then
   MsgBox "Informe um Fabricante válido", vbInformation
   Exit Sub
End If

If Not IsNumeric(dcFornecedor.BoundText) And dcFornecedor <> "<< Todos >>" Then
   MsgBox "Informe um Fornecedor válido", vbInformation
   Exit Sub
End If

If Not IsDate(de) Then
   MsgBox "Informe uma Data Inicial Válida!!!", vbInformation
   Exit Sub
End If

If Not IsDate(ate) Then
   MsgBox "Informe uma Data Final Válida!!!", vbInformation
   Exit Sub
End If

If Not IsNumeric(perc) Then
   MsgBox "Informe um percentual Valido!!!", vbInformation
   Exit Sub
End If
If MsgBox("Deseja aplicar o desconto com base nos dados informados?", vbInformation + vbYesNo) = vbNo Then Exit Sub

If AplicarDesconto(IIf(dcGrupo.BoundText = "<< Todos >>", 0, dcGrupo.BoundText), _
                   IIf(dcSubgrupo.BoundText = "<< Todos >>", 0, dcSubgrupo.BoundText), _
                   IIf(dcFabricante.BoundText = "<< Todos >>", 0, dcFabricante.BoundText), _
                   IIf(dcFornecedor.BoundText = "<< Todos >>", 0, dcFornecedor.BoundText), _
                   de, ate, perc, RetornaCodigoLojaMatriz) Then
   dcGrupo = ""
   dcSubgrupo = ""
   dcFabricante = ""
   dcFornecedor = ""
   ate_LostFocus
   MsgBox "Desconto Aplicado com sucesso !!!!!", vbInformation
Else
   MsgBox "Não foi possível aplicar o desconto solicitado." & vbCrLf & vbcrf & cMensagemContateOSuporte, vbInformation
 
End If


Exit Sub
skjdskjk:
MsgBox Err.Description
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !CHAVEUNICA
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
       Command3.SetFocus
    Else
       With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !codigo
                      Command3.SetFocus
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

Private Sub dcFabricante_LostFocus()
If Len(Trim(dcFabricante)) = 0 Then
   dcFabricante = "<< Todos >>"
End If
End Sub

 
Private Sub dcFornecedor_LostFocus()
If Len(Trim(dcFornecedor)) = 0 Then
   dcFornecedor = "<< Todos >>"
End If

End Sub

 
Private Sub dcGrupo_LostFocus()
If IsNumeric(dcGrupo.BoundText) Or Len(Trim(dcGrupo)) > 0 Then
   InicializaDC_SubGrupo RetornaCodigoLojaMatriz, IIf(Not IsNumeric(dcGrupo.BoundText), 0, dcGrupo.BoundText)
Else
   dcGrupo = "<< Todos >>"
End If
End Sub

Private Sub dcSubgrupo_LostFocus()
If Len(Trim(dcSubgrupo)) = 0 Then
   dcSubgrupo = "<< Todos >>"
End If
End Sub

Private Sub de_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
      If Not IsDate(de) Then
         MsgBox "Data digitada invalida!!!", vbInformation
         KeyAscii = 0
       End If
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskdjs
    
    If bAnulaFormActivate Then Exit Sub
     
    
    ListaDeProdutos.RecordSource = "select codigo,nome from cadproduto where codigo is null"
    ListaDeProdutos.Refresh
    PRODUTOS.RecordSource = "select codigo,nome from cadproduto where codigo is null"
    PRODUTOS.Refresh
    tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & RetornaCodigoLojaMatriz
    tabeladepreco.Refresh
    Grupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & RetornaCodigoLojaMatriz
    Grupo.Refresh
    de.SetFocus
    de.SelLength = Len(de)
    
    InicializarUI RetornaCodigoLojaMatriz
    
    
Exit Sub
skdjskdjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_Load()

nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

dDaoConnDinnamus.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoConnDinnamus.FechaConexaoUniversal , True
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
                   CODGRUPO = !codigo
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

Private Sub optPromocao_Click()
    optTodos.Value = False
End Sub

Private Sub optTodos_Click()
    optPromocao.Value = False
End Sub

Private Sub perc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsNumeric(perc) Then
      MsgBox "Percentual invalido!!!", vbInformation
      KeyAscii = 0
   
   End If

End If
End Sub
Function InicializarUI(nLoja As Integer) As Boolean
On Error GoTo kjkfjk

If Not InicializaDC_Grupo(nLoja) Then Exit Function

If Not InicializaDC_Fabricante(nLoja) Then Exit Function

If Not InicializaDC_Fornecedor(nLoja) Then Exit Function

InicializarUI = True

Exit Function
kjkfjk:
MsgBox Err.Description

End Function
Function InicializaDC_Grupo(nLoja As Integer) As Boolean
On Error GoTo skjdskjk
Dim cStringSQL As String

cStringSQL = "select codigo,descricao from grupo where not descricao is null and loja=" & nLoja & " order by descricao"

Set dcGrupo.RowSource = dDaoConnDinnamus.GerarResultSet(cStringSQL)
dcGrupo.ListField = "Descricao"
dcGrupo.BoundColumn = "Codigo"


InicializaDC_Grupo = True
Exit Function

skjdskjk:
MsgBox Err.Description
End Function

Function InicializaDC_SubGrupo(nLoja As Integer, nCodigoGrupo As Integer) As Boolean
On Error GoTo skjdskjk
Dim cStringSQL As String

cStringSQL = "select sg.codigo,sg.descricao from subgrupo sg inner join Grupo g on g.chaveunica=sg.codgrupo  where not sg.descricao is null and g.loja=" & nLoja & " and g.codigo=" & nCodigoGrupo & " order by sg.descricao"

Set dcSubgrupo.RowSource = dDaoConnDinnamus.GerarResultSet(cStringSQL)
dcSubgrupo.ListField = "Descricao"
dcSubgrupo.BoundColumn = "Codigo"


InicializaDC_SubGrupo = True
Exit Function

skjdskjk:
MsgBox Err.Description
End Function

Function InicializaDC_Fabricante(nLoja As Integer) As Boolean
On Error GoTo skjdskjk
Dim cStringSQL As String

cStringSQL = "select codigo,nome from fabricante where loja=" & nLoja & " and not nome is null order by nome"

Set dcFabricante.RowSource = dDaoConnDinnamus.GerarResultSet(cStringSQL)
dcFabricante.ListField = "Nome"
dcFabricante.BoundColumn = "Codigo"


InicializaDC_Fabricante = True
Exit Function

skjdskjk:
MsgBox Err.Description
End Function


Function InicializaDC_Fornecedor(nLoja As Integer) As Boolean
On Error GoTo skjdskjk
Dim cStringSQL As String

cStringSQL = "select codigo,nome from Fornecedores where loja=" & nLoja & " and not nome is null order by nome"

Set dcFornecedor.RowSource = dDaoConnDinnamus.GerarResultSet(cStringSQL)
dcFornecedor.ListField = "Nome"
dcFornecedor.BoundColumn = "Codigo"


InicializaDC_Fornecedor = True
Exit Function

skjdskjk:
MsgBox Err.Description
End Function



Function AplicarDesconto(nCodigoGrupo As Integer, nCodigoSubGrupo As Integer, nFabricante As Integer, nFornecedor As Integer, dDataInicial As Date, dDataFinal As Date, nPerc As Currency, nLoja As Integer) As Boolean
On Error GoTo skjskdjk
Dim bRetorno As Boolean

dDaoConnDinnamus.IniciarTransaction

bRetorno = AplicarDesconto_SQL(nCodigoGrupo, nCodigoSubGrupo, nFabricante, nFornecedor, dDataInicial, dDataFinal, nPerc, nLoja)

If bRetorno Then
   dDaoConnDinnamus.GravarTransacao
Else
   dDaoConnDinnamus.DefazerTransacao
End If

AplicarDesconto = bRetorno

Exit Function
skjskdjk:
MsgBox Err.Description

End Function
Function AplicarDesconto_SQL(nCodigoGrupo As Integer, nCodigoSubGrupo As Integer, nFabricante As Integer, nFornecedor As Integer, dDataInicial As Date, dDataFinal As Date, nPerc As Currency, nLoja As Integer) As Boolean
On Error GoTo skjskdjk

Dim cStringSQL As String

cStringSQL = "update Cadproduto set PermitirDesconto=1,DescPermitido=" & Replace(CStr(nPerc), ",", ".") & ",DescPermitidoDe='" & Format(dDataInicial, "mm/dd/yy") & "',DescPermitidoA='" & Format(dDataFinal, "mm/dd/yy") & "' where loja=" & nLoja & _
IIf(nCodigoGrupo = 0, "", " and grupo=" & nCodigoGrupo) & _
IIf(nCodigoSubGrupo = 0, "", " and subgrupo=" & nCodigoSubGrupo) & _
IIf(nFabricante = 0, "", " and fabricante=" & nFabricante) & _
IIf(nFornecedor = 0, "", " and chaveunica in (" & _
"select fp.Codigo from ForneceProduto fp  inner join Fornecedores f on f.idunico=fp.codigoforn where f.codigo=" & nFornecedor & _
" )")

dDaoConnDinnamus.ExecutaSQL cStringSQL

AplicarDesconto_SQL = True

Exit Function
skjskdjk:
MsgBox Err.Description

End Function

Private Sub SSTab1_Click(PreviousTab As Integer)
Me.KeyPreview = True
End Sub

