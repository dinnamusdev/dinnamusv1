VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form MudarDesconto 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Módulo de Promoções"
   ClientHeight    =   8325
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8430
   Icon            =   "MudarDesconto.frx":0000
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8325
   ScaleWidth      =   8430
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox CODSUBGRUPO 
      Height          =   315
      Left            =   5160
      TabIndex        =   22
      Top             =   7120
      Width           =   495
   End
   Begin VB.TextBox CODGRUPO 
      Height          =   315
      Left            =   1035
      TabIndex        =   21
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
      TabIndex        =   20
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
      TabIndex        =   19
      Top             =   6840
      Width           =   3135
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00D8D8D8&
      Caption         =   "Gerar Arquivo de Sincronismo"
      Height          =   345
      Left            =   360
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   7680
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
      TabIndex        =   16
      Top             =   7680
      Width           =   2565
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00D8D8D8&
      Caption         =   "&Concluir Lançamentos"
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
      TabIndex        =   13
      Top             =   5805
      Width           =   2020
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00DDECEE&
      Caption         =   "Produto"
      Height          =   640
      Left            =   120
      TabIndex        =   11
      Top             =   840
      Width           =   6495
      Begin VB.TextBox CodigoProduto 
         Height          =   300
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   6255
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDECEE&
      Caption         =   "Promoção"
      Height          =   640
      Left            =   4080
      TabIndex        =   8
      Top             =   120
      Width           =   2535
      Begin MSMask.MaskEdBox perc 
         Height          =   300
         Left            =   1200
         TabIndex        =   9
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
         TabIndex        =   10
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
         TabIndex        =   7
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
         TabIndex        =   6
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
      Bindings        =   "MudarDesconto.frx":1CFA
      Height          =   4245
      Left            =   120
      TabIndex        =   0
      Top             =   1560
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   7488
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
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
      TabIndex        =   15
      Top             =   7680
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   609
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin MSDataListLib.DataCombo grupoatual 
      Bindings        =   "MudarDesconto.frx":1D11
      Height          =   315
      Left            =   1530
      TabIndex        =   23
      Top             =   7125
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "MudarDesconto.frx":1D25
      Height          =   315
      Left            =   5655
      TabIndex        =   24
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
      TabIndex        =   14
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
      TabIndex        =   26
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
      TabIndex        =   25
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
      Height          =   1605
      Left            =   120
      TabIndex        =   18
      Top             =   6600
      Width           =   8175
   End
End
Attribute VB_Name = "MudarDesconto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(ate) Then
       MsgBox "Data digitada invalida!!!", vbInformation
       KeyAscii = 0
   Else
       SendKeys "{tab}"
   End If
End If
End Sub

Private Sub ate_LostFocus()
On Error GoTo skdjskdjk
    If IsDate(de) And IsDate(ate) Then
       produtos.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo & " and PermitirDesconto=1  order by codigo"
       produtos.Refresh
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
          gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto WHERE REFERENCIA ='" & CodigoProduto & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
          gradeprodutos.Refresh
          If gradeprodutos.Recordset.RecordCount = 0 Then
              gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto WHERE CODBARRAINT ='" & Val(CodigoProduto) & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
              gradeprodutos.Refresh
              If gradeprodutos.Recordset.RecordCount = 0 Then
                 gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto WHERE CODBARRAFORN ='" & CodigoProduto & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                 gradeprodutos.Refresh
                  If gradeprodutos.Recordset.RecordCount = 0 Then
                      If Len(Trim(CodigoProduto)) < 10 Then
                          ListaDeProdutos.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " and codigo=" & Val(CodigoProduto)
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
          ListaDeProdutos.RecordSource = "select * from CadProduto where CHAVEUNICA=" & gradeprodutos.Recordset!codigo
          ListaDeProdutos.Refresh
          CodigoProduto.Text = ListaDeProdutos.Recordset!Nome
          
    ElseIf Len(Trim(CodigoProduto)) > 10 Then
       ListaDeProdutos.RecordSource = "select * from CadProduto where nome like '" & CodigoProduto & "' and loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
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
       SeleMovEst.Show 1
       CodigoProduto.SetFocus
       CodigoProduto.SelLength = Len(CodigoProduto)
       Exit Sub
   End If
   With ListaDeProdutos.Recordset
        nCodigo = !codigo
        With produtos.Recordset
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
        !descPermitido = perc
        !DescPermitidoDe = de
        !DescPermitidoa = ate
        CodigoProduto = ""
        .Update
        .MoveLast
        produtos.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo & " and PermitirDesconto=1" & " order by codigo"
        produtos.Refresh
        produtos.Recordset.MoveLast
        ListaDeProdutos.RecordSource = "select codigo,nome from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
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
 With produtos.Recordset
      If MsgBox("Confirma a remoção deste item da relação ?", vbYesNo + vbCritical, "Remoção de Item") = vbYes Then
      If .AbsolutePosition > 0 Then
         !DescPermitidoDe = "01/01/01"
         !DescPermitidoa = "01/01/01"
         !PermitirDesconto = 0
         !descPermitido = 0
         .Update
         produtos.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo & " and PermitirDesconto=1" & " order by codigo"
         produtos.Refresh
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
 With produtos.Recordset
        
      If MsgBox("Confirma a remoção de TODOS OS ITENS da relação ?", vbYesNo + vbCritical, "Remoção de Item") = vbYes Then
        
      If .AbsolutePosition > 0 Then
         .MoveFirst
         While Not .EOF
                  !DescPermitidoDe = "01/01/01"
                  !DescPermitidoa = "01/01/01"
                  !PermitirDesconto = 0
                  !descPermitido = 0
                  .Update
                  .MoveNext
         Wend
         produtos.RecordSource = "select * from cadproduto where DescPermitidoDe>='" & Format(de, "mm/dd/yy") & "' and DescPermitidoA<='" & Format(ate, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo & " and PermitirDesconto=1" & " order by codigo"
         produtos.Refresh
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
    produtos.RecordSource = "SELECT * FROM CADPRODUTO WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo & " AND PermitirDesconto = 1" & IIf(Val(CODGRUPO) = 0, " ", " AND grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND subgrupo=" & CODSUBGRUPO)
    produtos.Refresh
ElseIf optTodos.Value = True Then
    produtos.RecordSource = "SELECT * FROM CADPRODUTO WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND subgrupo=" & CODSUBGRUPO)
    produtos.Refresh
End If
With produtos.Recordset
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
                tabeladepreco.RecordSource = "select * from itenstabelapreco  where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto inner join  cadproduto on itensgradeproduto.codigo=cadproduto.chaveunica where cadproduto.codigo=" & produtos.Recordset!codigo & " and cadproduto.loja=" & produtos.Recordset!Loja & ")"
                tabeladepreco.Refresh
                nPrecoVenda = 0
                If tabeladepreco.Recordset.RecordCount > 0 Then
                   nPrecoVenda = tabeladepreco.Recordset!precovenda
                End If
                cLinha = Trim(Str(produtos.Recordset!Loja)) & ";" & Trim(produtos.Recordset!codigo) & ";" & IIf(IsNull(produtos.Recordset!PermitirDesconto), "False", produtos.Recordset!PermitirDesconto) & ";" & IIf(IsNull(produtos.Recordset!DescPermitidoDe), "", Trim(Format(produtos.Recordset!DescPermitidoDe, "DD/MM/YYYY"))) & ";" & IIf(IsNull(produtos.Recordset!DescPermitidoa), "", Trim(Format(produtos.Recordset!DescPermitidoa, "DD/MM/YYYY"))) & ";" & nPrecoVenda & ";" & IIf(IsNull(produtos.Recordset!descPermitido), "0", produtos.Recordset!descPermitido)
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

With produtos.Recordset
     
        nArquivoLivre = FreeFile
        Open "a:\promocao.din" For Input As #nArquivoLivre
        cConteudodoArquivo = ""
        cLetra = " "
        i = 1
        
        While Not EOF(nArquivoLivre)
             Line Input #nArquivoLivre, cLetra
             aDados = Split(cLetra, ";")
             produtos.RecordSource = "select * from cadproduto where  codigo = " & aDados(1) & " and loja=" & Form1.lojaAtual.Recordset!codigo
             produtos.Refresh
             With produtos.Recordset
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
                           !descPermitido = aDados(6)
                        End If
                        tabeladepreco.RecordSource = "select * from itenstabelapreco  where codigoproduto in (select itensgradeproduto.chaveunica from itensgradeproduto inner join  cadproduto on itensgradeproduto.codigo=cadproduto.chaveunica where cadproduto.codigo=" & aDados(1) & " and cadproduto.loja=" & Form1.lojaAtual.Recordset!codigo & ")"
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
        produtos.RecordSource = "select * from cadproduto where PermitirDesconto = 1 AND loja=" & Form1.lojaAtual.Recordset!codigo & " order by codigo"
        produtos.Refresh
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

Private Sub de_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
      If Not IsDate(de) Then
         MsgBox "Data digitada invalida!!!", vbInformation
         KeyAscii = 0
      Else
         SendKeys "{tab}"
      End If
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskdjs
    
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    
    ListaDeProdutos.RecordSource = "select codigo,nome from cadproduto where codigo is null"
    ListaDeProdutos.Refresh
    produtos.RecordSource = "select codigo,nome from cadproduto where codigo is null"
    produtos.Refresh
    tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
    tabeladepreco.Refresh
    Grupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
    Grupo.Refresh
    de.SetFocus
    de.SelLength = Len(de)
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
   Else
      SendKeys "{tab}"
   End If

End If
End Sub
