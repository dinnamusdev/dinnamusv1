VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form Consultaregistrar 
   BackColor       =   &H00DCF9FA&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "DinnamuS - Consulta de Pedido"
   ClientHeight    =   7110
   ClientLeft      =   1800
   ClientTop       =   1695
   ClientWidth     =   11565
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H0080FFFF&
   Icon            =   "ConsultaRegistrar.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Picture         =   "ConsultaRegistrar.frx":1CFA
   ScaleHeight     =   7110
   ScaleWidth      =   11565
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "ConsultaRegistrar.frx":2FC6
      Height          =   2640
      Left            =   2220
      TabIndex        =   19
      Top             =   555
      Visible         =   0   'False
      Width           =   5700
      _ExtentX        =   10054
      _ExtentY        =   4657
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777152
      HeadLines       =   1
      RowHeight       =   19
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
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "nome"
         Caption         =   "Fornecedores"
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
            ColumnWidth     =   4995,213
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox busca1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "ConsultaRegistrar.frx":2FDA
      Left            =   240
      List            =   "ConsultaRegistrar.frx":2FE4
      Style           =   2  'Dropdown List
      TabIndex        =   20
      Top             =   240
      Width           =   1995
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DCF9FA&
      Caption         =   "Consulta"
      Height          =   1150
      Left            =   60
      TabIndex        =   17
      Top             =   0
      Width           =   11415
      Begin VB.CheckBox ckData 
         BackColor       =   &H00DCF9FA&
         Caption         =   "Data Entrega"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   160
         TabIndex        =   22
         Top             =   840
         Width           =   1335
      End
      Begin VB.CheckBox ckPrev 
         BackColor       =   &H00DCF9FA&
         Caption         =   "Prev.Entrega"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   160
         TabIndex        =   21
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox par1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2160
         TabIndex        =   18
         Top             =   240
         Width           =   3255
      End
      Begin MSMask.MaskEdBox datai 
         Height          =   315
         Left            =   2160
         TabIndex        =   23
         Top             =   675
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   315
         Left            =   4035
         TabIndex        =   24
         Top             =   675
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin DevPowerFlatBttn.FlatBttn BtProcurar 
         Height          =   765
         Left            =   6120
         TabIndex        =   28
         Top             =   255
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1349
         AutoSize        =   0   'False
         BackColor       =   12648447
         Caption         =   "&Encontrar"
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
         Picture         =   "ConsultaRegistrar.frx":3004
      End
      Begin DevPowerFlatBttn.FlatBttn FlatBttn1 
         Height          =   765
         Left            =   7455
         TabIndex        =   29
         Top             =   255
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   1349
         AutoSize        =   0   'False
         BackColor       =   8454143
         Caption         =   "&Ver Detalhes"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "ConsultaRegistrar.frx":3C92
      End
      Begin DevPowerFlatBttn.FlatBttn FlatBttn6 
         Height          =   765
         Left            =   8910
         TabIndex        =   30
         Top             =   255
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1349
         Style           =   1
         AutoSize        =   0   'False
         BackColor       =   12648447
         Caption         =   "&Gerar Preço de Venda"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "ConsultaRegistrar.frx":4ADE
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   915
         Left            =   5680
         TabIndex        =   27
         Top             =   180
         Width           =   5655
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00DCF9FA&
         BackStyle       =   0  'Transparent
         Caption         =   "De"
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
         Left            =   1800
         TabIndex        =   26
         Top             =   720
         Width           =   210
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00DCF9FA&
         BackStyle       =   0  'Transparent
         Caption         =   "A"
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
         Left            =   3720
         TabIndex        =   25
         Top             =   720
         Width           =   120
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaRegistrar.frx":5E76
      Height          =   3000
      Left            =   60
      TabIndex        =   0
      Top             =   1620
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   5292
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14941951
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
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
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "codigo"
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
         DataField       =   "data"
         Caption         =   "Data Ped."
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
         DataField       =   "cliente"
         Caption         =   "Fornecedor"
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
         DataField       =   "dataprevdevol"
         Caption         =   "Prev. de Entrega"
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
         DataField       =   "datadevolucao"
         Caption         =   "Data Entrega"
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
      BeginProperty Column05 
         DataField       =   "situ"
         Caption         =   "Situação"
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
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1260,284
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2789,858
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1830,047
         EndProperty
         BeginProperty Column04 
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1065,26
         EndProperty
      EndProperty
   End
   Begin VB.TextBox prima 
      DataField       =   "sequencia"
      DataSource      =   "tabetiqueta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   7320
      TabIndex        =   16
      Text            =   "S"
      Top             =   3840
      Visible         =   0   'False
      Width           =   165
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H80000006&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   360
      Left            =   8685
      TabIndex        =   15
      Top             =   1215
      Width           =   1065
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H80000008&
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRs"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   360
      Left            =   360
      TabIndex        =   14
      Top             =   1215
      Width           =   915
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H80000008&
      DataField       =   "cliente"
      DataSource      =   "datPrimaryRs"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   360
      Left            =   1305
      TabIndex        =   13
      Top             =   1215
      Width           =   7365
   End
   Begin Crystal.CrystalReport etiq 
      Left            =   9330
      Top             =   3645
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "etiqueta01.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00D2F7F9&
      Caption         =   "Situação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   2610
      Left            =   10100
      TabIndex        =   6
      Top             =   1500
      Width           =   1440
      Begin VB.OptionButton Option4 
         BackColor       =   &H00D2F7F9&
         Caption         =   "&Todos"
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
         Left            =   120
         TabIndex        =   10
         Top             =   2085
         Value           =   -1  'True
         Width           =   1185
      End
      Begin VB.OptionButton Option3 
         BackColor       =   &H00D2F7F9&
         Caption         =   "At&endido"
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
         Left            =   120
         TabIndex        =   9
         Top             =   1530
         Width           =   1185
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H00D2F7F9&
         Caption         =   "&Atrasado"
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
         Left            =   120
         TabIndex        =   8
         Top             =   945
         Width           =   1185
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00D2F7F9&
         Caption         =   "&Pendente"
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
         Left            =   105
         TabIndex        =   7
         Top             =   435
         Width           =   1185
      End
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   4755
      Top             =   3660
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
      RecordSource    =   "select * from dadosPED where codigo=null"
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
   Begin MSAdodcLib.Adodc data1 
      Height          =   345
      Left            =   4905
      Top             =   3210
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
      RecordSource    =   "select * from itensPed where codigo is null"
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
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ConsultaRegistrar.frx":5E91
      Height          =   2040
      Left            =   90
      TabIndex        =   2
      Top             =   4965
      Width           =   9930
      _ExtentX        =   17515
      _ExtentY        =   3598
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14941951
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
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
         DataField       =   "descricao"
         Caption         =   "Produto"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nomecor"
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
      BeginProperty Column02 
         DataField       =   "codtam"
         Caption         =   "Tam"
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
         DataField       =   "unidade"
         Caption         =   "U.V."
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
         DataField       =   "qtdevolve"
         Caption         =   "Qt.Ped"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "quantidade"
         Caption         =   "Qt.Atend."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "preco"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "00.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "total"
         Caption         =   "Total"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   3030,236
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   540,284
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1170,142
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1154,835
         EndProperty
      EndProperty
   End
   Begin DevPowerFlatBttn.FlatBttn FlatBttn2 
      Height          =   765
      Left            =   10275
      TabIndex        =   5
      Top             =   6090
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   1349
      AutoSize        =   0   'False
      BackColor       =   12648447
      Caption         =   "&Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   -2147483630
      Object.ToolTipText     =   ""
      MousePointer    =   1
      Picture         =   "ConsultaRegistrar.frx":5EA5
   End
   Begin VB.TextBox Text1 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRs"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   2820
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   1830
      Visible         =   0   'False
      Width           =   1170
   End
   Begin DevPowerFlatBttn.FlatBttn FlatBttn5 
      Height          =   765
      Left            =   10280
      TabIndex        =   3
      Top             =   4320
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   1349
      AutoSize        =   0   'False
      BackColor       =   12648447
      Caption         =   "&Imprimir"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   -2147483630
      Object.ToolTipText     =   ""
      MousePointer    =   1
      Picture         =   "ConsultaRegistrar.frx":6C1B
   End
   Begin MSAdodcLib.Adodc Parametros 
      Height          =   330
      Left            =   7320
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
      RecordSource    =   "select * from ParRelatorios"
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
   Begin DevPowerFlatBttn.FlatBttn FlatBttn3 
      Height          =   765
      Left            =   10275
      TabIndex        =   11
      Top             =   5205
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   1349
      AutoSize        =   0   'False
      BackColor       =   12648447
      Caption         =   "E&tiquetas"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   -2147483630
      Object.ToolTipText     =   ""
      MousePointer    =   1
      Picture         =   "ConsultaRegistrar.frx":7973
   End
   Begin Crystal.CrystalReport Registro 
      Left            =   7845
      Top             =   2070
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin MSAdodcLib.Adodc grade 
      Height          =   330
      Left            =   7350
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
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      DataField       =   "imgbarra"
      DataSource      =   "tabetiqueta"
      FillStyle       =   0  'Solid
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
      Height          =   690
      Left            =   5175
      ScaleHeight     =   660
      ScaleWidth      =   4380
      TabIndex        =   12
      Top             =   3255
      Width           =   4410
   End
   Begin MSAdodcLib.Adodc data4 
      Height          =   330
      Left            =   8400
      Top             =   3120
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from Fornecedores where codigo = null order by nome "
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
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   2835
      Left            =   10095
      TabIndex        =   31
      Top             =   4200
      Width           =   1440
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Itens da Nota"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   285
      Left            =   90
      TabIndex        =   1
      Top             =   4680
      Width           =   2355
   End
   Begin VB.Menu menu 
      Caption         =   "menu"
      Index           =   1
      Visible         =   0   'False
      Begin VB.Menu menu11 
         Caption         =   "Sobre  o Preço do Pedido"
         Index           =   2
      End
      Begin VB.Menu menu11 
         Caption         =   "Sobre o Preço da Nota"
         Index           =   3
      End
   End
End
Attribute VB_Name = "Consultaregistrar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BtProcurar_Click()
On Error GoTo sakjsadkjsa

 If Option1.Value = True Then
         cTipo = "Pendente"
      ElseIf Option2.Value = True Then
         cTipo = "Atrasado"
      ElseIf Option3.Value = True Then
         cTipo = "Atendido"
      ElseIf Option4.Value = True Then
         cTipo = "Todos"
      End If

If Len(Trim(par1.Text)) = 0 And (ckPrev.Value = 1 Or ckData.Value = 1) Then
    If IsDate(DataI) = True And IsDate(DataF) = True Then
         If ckPrev.Value = 1 Then
            datPrimaryRs.RecordSource = "SELECT codigo, cliente, data, vlrtotalnr, nrnota, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & "and  dataprevdevol>='" & Format(DataI, "mm/dd/yy") & "' and dataprevdevol<='" & Format(DataF, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryRs.Refresh
         ElseIf ckData.Value = 1 Then
            datPrimaryRs.RecordSource = "SELECT codigo, cliente, data, vlrtotalnr, nrnota, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & "and  datadevolucao>='" & Format(DataI, "mm/dd/yy") & "' and datadevolucao<='" & Format(DataF, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryRs.Refresh
         End If
    Else
         If ckPrev.Value = 1 Then
            datPrimaryRs.RecordSource = "SELECT codigo, cliente, data, vlrtotalnr, nrnota, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryRs.Refresh
         ElseIf ckData.Value = 1 Then
            datPrimaryRs.RecordSource = "SELECT codigo, cliente, data, nrnota, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryRs.Refresh
         End If
    End If
ElseIf Len(Trim(busca1)) > 0 And Len(Trim(par1.Text)) > 0 And (ckPrev.Value = 1 Or ckData.Value = 1) Then
    If Trim(busca1) = "Fornecedor" Then
        If IsDate(DataI) = True And IsDate(DataF) = True Then
             If ckPrev.Value = 1 Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and  dataprevdevol>='" & Format(DataI, "mm/dd/yy") & "' and dataprevdevol<='" & Format(DataF, "mm/dd/yy") & "' and cliente='" & par1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             ElseIf ckData.Value = 1 Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and  datadevolucao>='" & Format(DataI, "mm/dd/yy") & "' and datadevolucao<='" & Format(DataF, "mm/dd/yy") & "' and cliente='" & par1 & "'and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             End If
        Else
             If ckPrev.Value = 1 Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and cliente='" & par1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             ElseIf ckData.Value = 1 Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and cliente='" & par1 & "'and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             End If
        End If
    ElseIf Trim(busca1) = "Código da Nota" Then
        If IsDate(DataI) = True And IsDate(DataF) = True Then
             If ckPrev.Value = 1 Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota,data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and  dataprevdevol>='" & Format(DataI, "mm/dd/yy") & "' and dataprevdevol<='" & Format(DataF, "mm/dd/yy") & "' and codigo='" & par1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             ElseIf ckData.Value = 1 Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and  datadevolucao>='" & Format(DataI, "mm/dd/yy") & "' and datadevolucao<='" & Format(DataF, "mm/dd/yy") & "' and codigo='" & par1 & "'and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             End If
        Else
             If busca2 = "Prev.Entrega" Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and codcliente='" & par1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             ElseIf busca2 = "Data Entrega" Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and codcliente='" & par1 & "'and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
             End If
        End If
    End If
ElseIf Len(Trim(busca1)) > 0 And Len(Trim(par1.Text)) > 0 And (ckPrev.Value = 0 And ckData.Value = 0) Then
    If Trim(busca1) = "Fornecedor" Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and cliente='" & par1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
    ElseIf Trim(busca1) = "Código da Nota" Then
                datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S')" & IIf(cTipo <> "Todos", "and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='" & cTipo & "'", " and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())=dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())") & " and codigo='" & par1 & "'and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
    End If
Else
    datPrimaryRs.RecordSource = "SELECT * From dadosPed WHERE codigo = null"
    datPrimaryRs.Refresh
End If

Exit Sub
sakjsadkjsa:
MsgBox Err.Description
Resume Next

End Sub

Private Sub busca1_Change()
If busca1.Text = "Código da Nota" Then
    par1.Enabled = False
Else
    par1.Enabled = True
End If
End Sub

Private Sub ckData_GotFocus()
If ckPrev.Value = 1 Then
    ckPrev.Value = 0
End If
End Sub

Private Sub ckPrev_GotFocus()
If ckData.Value = 1 Then
    ckData.Value = 0
End If
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   BtProcurar_Click
End If
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DataF.SetFocus
        DataF.SelLength = Len(DataF)
    End If
End Sub

Private Sub dbgrid4_KeyPress(KeyAscii As Integer)
On Error GoTo ErroGrid4_Keyup
        If Data4.Recordset.RecordCount > 0 Then
            If KeyAscii > 40 Then
               par1.Text = par1.Text & IIf(KeyCode = 190, ".", Chr(KeyCode))
               SendKeys "{end}"
               par1.SetFocus
               With Data4.Recordset
                   .Find ("nome LIKE '" & par1 & "*'")
                   If .EOF Then
                      MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   End If
               End With
            End If
            
            If KeyAscii = 8 Then
               par1.SetFocus
               SendKeys "{backspace}"
            End If

            If KeyAscii = 13 Then
               If Not IsNull(Data4.Recordset!nome) Then
                     par1.Text = IIf(Len(Trim(Data4.Recordset!nome)) > 0, Data4.Recordset!nome, "")
                     dbgrid4.Visible = False
                     BtProcurar.SetFocus
                  End If
            End If
            If KeyAscii = 27 Then
                dbgrid4.Visible = False
                par1.SetFocus
            End If
        End If
Exit Sub
ErroGrid4_Keyup:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid4_LostFocus()
    dbgrid4.Visible = False
End Sub

Private Sub FlatBttn1_Click()
On Error GoTo skjdskj

If Trim(Text4) <> "Atendido" Then
   PedidoRegistrar.tipodocumento = "Pedido"
Else
   PedidoRegistrar.tipodocumento = "Registrar Compra"
End If
 
PedidoRegistrar.LocalBloqueado = "S"

PedidoRegistrar.datPrimaryRs.RecordSource = "select * from dadosped where codigo=" & datPrimaryRs.Recordset!codigo & " and loja=" & Form1.lojaAtual.Recordset!codigo
PedidoRegistrar.datPrimaryRs.Refresh

PedidoRegistrar.Data1.RecordSource = "select * from itensPEd where codigo=" & datPrimaryRs.Recordset!codigo & " order by IDUNICO"
PedidoRegistrar.Data1.Refresh
           
PedidoRegistrar.data7.RecordSource = "select * from parcPEd where codigo=" & datPrimaryRs.Recordset!codigo & "  ORDER BY IDUNICO"
PedidoRegistrar.data7.Refresh
           
PedidoRegistrar.data5.RecordSource = "select * from pagtoPEd where codigo=" & datPrimaryRs.Recordset!codigo & "  ORDER BY IDUNICO"
PedidoRegistrar.data5.Refresh

PedidoRegistrar.Show 1

Exit Sub
skjdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FlatBttn2_Click()
Unload Me
End Sub

Private Sub FlatBttn3_Click()
On Error GoTo dkjsdjkds



Exit Sub
dkjsdjkds:
MsgBox Err.Description
Exit Sub
Resume Next
End Sub

Private Sub FlatBttn4_GotFocus()
On Error GoTo dkfjk

busca1.Clear
busca1.AddItem ("Código")
busca1.AddItem ("Fornecedor")
busca1.SetFocus

     If Option1.Value = True Then
         cTipo = "Pendente"
      ElseIf Option2.Value = True Then
         cTipo = "Atrasado"
      ElseIf Option3.Value = True Then
         cTipo = "Atendido"
      ElseIf Option4.Value = True Then
         cTipo = "Todos"
      End If
      If cTipo <> "Todos" Then
         datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S') and dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) ='" & cTipo & "' and loja=" & Form1.lojaAtual.Recordset!codigo
         datPrimaryRs.Refresh
      Else
         datPrimaryRs.RecordSource = "SELECT codigo, cliente, vlrtotalnr, nrnota, data, dataprevdevol,datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S') and loja=" & Form1.lojaAtual.Recordset!codigo
         datPrimaryRs.Refresh
      End If
      par1 = ""


Exit Sub
dkfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FlatBttn5_Click()
On Error GoTo sakjsdkj

Parametros.Refresh
  With Parametros.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
                    .Delete
                    .MoveNext
          Wend
       End If
          If Option1.Value = True Then
             cTipo = "Pendente"
          ElseIf Option2.Value = True Then
                 cTipo = "Atrasado"
          ElseIf Option3.Value = True Then
                 cTipo = "Atendido"
          ElseIf Option4.Value = True Then
                 cTipo = "Todos"
          End If
          
          .AddNew
          !codigo = Form1.lojaAtual.Recordset!codigo
          !DataI = IIf(IsDate(DataI), DataI, Null)
          !DataF = IIf(IsDate(DataF), DataF, Null)
          !PARTEXTO1 = cTipo
          
          .Update
       
  End With

If Len(Trim(busca1)) = 0 And Len(Trim(busca2)) > 0 Then
   
         If busca2 = "Prev.Entrega" Then
            cCriterio = "{dadosped.dataprevdevol}>=#" & Format(DataI, "mm/dd/yy") & "# and {dadosped.dataprevdevol}<=#" & Format(DataF, "mm/dd/yy") & "#"
            
         ElseIf busca2 = "Data Entrega" Then
                cCriterio = "{dadosped.datadevolucao}>=#" & Format(DataI, "mm/dd/yy") & "# and {dadosped.datadevolucao}<=#" & Format(DataF, "mm/dd/yy") & "#"
         End If

   
ElseIf Len(Trim(busca1)) > 0 And Len(Trim(busca2)) > 0 Then
         If busca2 = "Prev.Entrega" Then
            cRet = IIf(conector = "E", "and", "or") & " {dadosped.cliente}='" & par1 & "'"
            cCriterio = "{dadosped.dataprevdevol}>=#" & Format(DataI, "mm/dd/yy") & "# and {dadosped.dataprevdevol}<=#" & Format(DataF, "mm/dd/yy") & "# " & cRet
         ElseIf busca2 = "Data Entrega" Then
               cRet = IIf(conector = "E", "and", "or") & " {dadosped.cliente}='" & par1 & "'"
               cCriterio = "{dadosped.datadevolucao}>=#" & Format(DataI, "mm/dd/yy") & "# and {dadosped.datadevolucao}<=#" & Format(DataF, "mm/dd/yy") & "# " & cRet
         End If

ElseIf Len(Trim(busca1)) > 0 And Len(Trim(busca2)) = 0 Then
         
            cCriterio = "{dadosped.cliente}='" & par1 & "'"
            
End If

            ret = Registro.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
            Registro.WindowState = crptMaximized
    
            Registro.ReportFileName = "RelatorioDePedidos.rpt"
            If Len(Trim(cCriterio)) > 0 Then
               Registro.SelectionFormula = cCriterio
            End If
            Registro.WindowShowPrintSetupBtn = True
            Registro.WindowState = crptMaximized
            Registro.RetrieveDataFiles
            Registro.Action = 1




Exit Sub
sakjsdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FlatBttn6_Click()
On Error GoTo dkfjdkj

If FlatBttn6.Checked = True Then
    Me.PopupMenu Menu.Item(1), , FlatBttn6.Left, FlatBttn6.Top + 750
End If

Exit Sub
dkfjdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo dfljfdkj

    Data4.Refresh
    Option4.SetFocus
    Option4_Click

Exit Sub
dfljfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MSHFlexGrid1_Click()

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
Unload PedidoRegistrar
End Sub

Private Sub menu11_Click(Index As Integer)
If Index = 2 Then
   Calcula_Preco ("Pedido")
ElseIf Index = 3 Then
   Calcula_Preco ("Nota")
End If
End Sub
Private Sub Calcula_Preco(cTipo)
On Error GoTo dkfdjkfj
With datPrimaryRs.Recordset
    If .AbsolutePosition > 0 Then
       If Trim(!Situ) = "Atendido" Then
            GerarPrecodeVenda.nota.Text = !nrnota
            GerarPrecodeVenda.codigoregistrar = !codigo
            GerarPrecodeVenda.fornecedor = !cliente
            GerarPrecodeVenda.tipo_calculo = cTipo
            GerarPrecodeVenda.VALOR = !vlrtotalnr
            GerarPrecodeVenda.Show 1
       Else
            MsgBox " Não se pode gerar o preço de compra, ou o de custo, em um pedido " & !Situ
       End If
    End If

End With
Exit Sub
dkfdjkfj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub Option1_Click()
On Error GoTo skjsdkjs

    If Option1.Value = True Then
       datPrimaryRs.RecordSource = "SELECT codigo, cliente,data, dataprevdevol, datadevolucao, vlrtotalnr, nrnota, dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S') and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='Pendente' and loja=" & Form1.lojaAtual.Recordset!codigo
       datPrimaryRs.Refresh
        If datPrimaryRs.Recordset.RecordCount <= 0 Then
            datPrimaryRs.RecordSource = "SELECT * From dadosPed WHERE codigo=null"
        End If
    End If


Exit Sub
skjsdkjs:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Option2_Click()
On Error GoTo skjsdkjs

    If Option2.Value = True Then
        datPrimaryRs.RecordSource = "SELECT codigo, cliente, data, dataprevdevol, vlrtotalnr, nrnota, datadevolucao , dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S') and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='Atrasado' and loja=" & Form1.lojaAtual.Recordset!codigo
        datPrimaryRs.Refresh
        If datPrimaryRs.Recordset.RecordCount <= 0 Then
            datPrimaryRs.RecordSource = "SELECT * From dadosPed WHERE codigo=null"
        End If
    End If

Exit Sub
skjsdkjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Option3_Click()
On Error GoTo skjsdkjs
    If Option3.Value = True Then
        datPrimaryRs.RecordSource = "SELECT codigo, cliente, data, dataprevdevol,datadevolucao, vlrtotalnr, nrnota, dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S') and  dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE())='Atendido' and loja=" & Form1.lojaAtual.Recordset!codigo
        datPrimaryRs.Refresh
        If datPrimaryRs.Recordset.RecordCount <= 0 Then
            datPrimaryRs.RecordSource = "SELECT * From dadosPed WHERE codigo=null"
        End If
    End If
Exit Sub
skjsdkjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Option4_Click()
On Error GoTo skjsdkjs
    If Option4.Value = True Then
        datPrimaryRs.RecordSource = "SELECT codigo, cliente,data, dataprevdevol, vlrtotalnr, nrnota, datadevolucao, dbo.SituacaoPedido(feito, recebido, dataprevdevol, GETDATE()) AS Situ From dadosPed WHERE (feito = 'S') and loja=" & Form1.lojaAtual.Recordset!codigo
        datPrimaryRs.Refresh
        If datPrimaryRs.Recordset.RecordCount <= 0 Then
            datPrimaryRs.RecordSource = "SELECT * From dadosPed WHERE codigo=null"
        End If
    End If
Exit Sub
skjsdkjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub par1_GotFocus()
    par1.SelStart = 0
    par1.SelLength = Len(par1)
    Me.KeyPreview = False
End Sub

Private Sub par1_KeyPress(KeyAscii As Integer)
On Error GoTo errobusca
    If KeyAscii = 13 Then
        KeyAscii = 0
        With datPrimaryRs.Recordset
             If Trim(busca1.Text) = "Fornecedor" And Len(Trim(par1.Text)) > 0 Then
                    dbgrid4.Visible = True
                    dbgrid4.SetFocus
                    dbgrid4.Refresh
                    Data4.RecordSource = "SELECT * FROM Fornecedores WHERE NOME LIKE '" & Trim(par1.Text) & "%' order by nome"
                    Data4.Refresh
                    dbgrid4.Refresh
                    SendKeys "{home}"
              Else
                    DataI.SetFocus
              End If
        End With
    End If
Exit Sub
errobusca:
MsgBox Err.Description
Resume Next
End Sub

Private Sub par1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DFKJFDKJ
        KeyCode = 0
Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Text1_Change()
On Error GoTo dfljfdkj
         
          Data1.RecordSource = "select * from itensPEd where codigo=" & Val(Text1) & " order by IDUNICO"
          Data1.Refresh
          If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
          If prima = "S" Then
             prima = "N"
          Else
             If Not IsNull(datPrimaryRs.Recordset!Situ) Then
                Text4 = datPrimaryRs.Recordset!Situ
             End If
          End If
          End If
Exit Sub
dfljfdkj:
MsgBox Err.Description
Resume Next
           
End Sub

