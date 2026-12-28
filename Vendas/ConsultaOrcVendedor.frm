VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaOrcVendedor 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Automação DinnamuS - Consulta de Vendas"
   ClientHeight    =   8415
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11700
   Icon            =   "ConsultaOrcVendedor.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8415
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btRelatorio 
      Caption         =   "&Relatório Detalhado"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8610
      TabIndex        =   16
      Top             =   7650
      Width           =   3060
   End
   Begin VB.CommandButton btAgenda 
      Caption         =   "&Agenda"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8610
      TabIndex        =   14
      Top             =   7245
      Width           =   3060
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00000000&
      Caption         =   "RESUMOS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   2535
      Left            =   8640
      TabIndex        =   8
      Top             =   4680
      Width           =   2985
      Begin MSMask.MaskEdBox TotalEfet 
         Height          =   480
         Left            =   150
         TabIndex        =   10
         Top             =   705
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   847
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TotalPend 
         Height          =   480
         Left            =   150
         TabIndex        =   12
         Top             =   1740
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   847
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         BackColor       =   &H0080FFFF&
         Caption         =   "TOTAL DE PENDENTES"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   30
         TabIndex        =   11
         Top             =   1470
         Width           =   2940
      End
      Begin VB.Label Label1 
         BackColor       =   &H0080FFFF&
         Caption         =   "TOTAL DE EFETIVADO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   9
         Top             =   435
         Width           =   2940
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      Caption         =   "ORÇAMENTOS PENDENTES"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   3615
      Left            =   120
      TabIndex        =   6
      Top             =   4680
      Width           =   8430
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "ConsultaOrcVendedor.frx":1E5A
         Height          =   3060
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   8190
         _ExtentX        =   14446
         _ExtentY        =   5398
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   12648447
         ForeColor       =   0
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "data"
            Caption         =   "Data"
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
         BeginProperty Column01 
            DataField       =   "cliente"
            Caption         =   "Cliente"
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
            DataField       =   "Sequencial"
            Caption         =   "Sequencial"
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
            DataField       =   "codigo"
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
         BeginProperty Column04 
            DataField       =   "valortotal"
            Caption         =   "Valor Bruto"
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
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1080
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   2729,764
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1305,071
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1184,882
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1170,142
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "ORÇAMENTOS EFETIVADOS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   4095
      Left            =   135
      TabIndex        =   3
      Top             =   480
      Width           =   11520
      Begin MSDataGridLib.DataGrid formas 
         Bindings        =   "ConsultaOrcVendedor.frx":1E70
         Height          =   1935
         Left            =   7050
         TabIndex        =   4
         Top             =   2115
         Width           =   4515
         _ExtentX        =   7964
         _ExtentY        =   3413
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   12648447
         ForeColor       =   0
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "grupoforma"
            Caption         =   "Forma de Pagamento"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "###,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "valor"
            Caption         =   "Valor"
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
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   2654,929
            EndProperty
            BeginProperty Column01 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1230,236
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "ConsultaOrcVendedor.frx":1E83
         Height          =   1785
         Left            =   120
         TabIndex        =   5
         Top             =   315
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   3149
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   12648447
         ForeColor       =   0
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "data"
            Caption         =   "Data"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "cliente"
            Caption         =   "Cliente"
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
            DataField       =   "sequencial"
            Caption         =   "Sequencial"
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
            DataField       =   "codigo"
            Caption         =   "Codigo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "valor"
            Caption         =   "Valor Bruto"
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
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1560,189
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   4710,047
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1409,953
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1395,213
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1500,095
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dgrProdutos 
         Bindings        =   "ConsultaOrcVendedor.frx":1E98
         Height          =   1920
         Left            =   105
         TabIndex        =   15
         Top             =   2115
         Width           =   6930
         _ExtentX        =   12224
         _ExtentY        =   3387
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   12648447
         ForeColor       =   0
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "descricao"
            Caption         =   "Item do Orçamento"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "quantidade"
            Caption         =   "Qtd."
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "LIQUIDO"
            Caption         =   "Valor"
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
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   4710,047
            EndProperty
            BeginProperty Column01 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   494,929
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1035,213
            EndProperty
         EndProperty
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8610
      TabIndex        =   0
      Top             =   8040
      Width           =   3060
   End
   Begin MSAdodcLib.Adodc Vendas 
      Height          =   330
      Left            =   5040
      Top             =   2160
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
      RecordSource    =   "select * from dadosorc where codigo=null"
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
   Begin MSAdodcLib.Adodc COTACAO 
      Height          =   330
      Left            =   1110
      Top             =   1455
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
      RecordSource    =   "select * from dadosorc where codigo=null"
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
   Begin VB.TextBox opcao 
      Height          =   285
      Left            =   4695
      TabIndex        =   1
      Text            =   "3"
      Top             =   7260
      Visible         =   0   'False
      Width           =   555
   End
   Begin MSAdodcLib.Adodc pgto 
      Height          =   330
      Left            =   1890
      Top             =   1440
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
      RecordSource    =   "select * from pagtoorc where codigo=null"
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
      DataField       =   "codigo"
      DataSource      =   "Vendas"
      Height          =   330
      Left            =   5040
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   5520
      Visible         =   0   'False
      Width           =   1005
   End
   Begin MSAdodcLib.Adodc itensgradeproduto 
      Height          =   330
      Left            =   120
      Top             =   3240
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
      RecordSource    =   "select * from itensorc where codigo is null"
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
   Begin VB.Label lbTítulo 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "RESUMO DE VENDAS DO VENDEDOR"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   50
      Width           =   11655
   End
End
Attribute VB_Name = "ConsultaOrcVendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vNomeVendedor As String
Public vConsultaIndependente As String
Public Cod_Controle_Caixa As String
Public vControle As Integer

Private Sub btRelatorio_Click()
On Error GoTo skdjskdjs
    
    RelVendasAnalise.CODVENDEDOR = CStr(opcao)
    RelVendasAnalise.CODVENDEDOR.Enabled = False
    RelVendasAnalise.nomevendedor = vNomeVendedor
    RelVendasAnalise.nomevendedor.Enabled = False
    RelVendasAnalise.Show 1

Exit Sub
skdjskdjs:
MsgBox Err.Description & "-" & Err.Number
Resume Next
End Sub

Private Sub Command1_Click()
            Unload Me
End Sub

Private Sub btAgenda_Click()
    frmAgenda.vCodLoja = Form1.lojaAtual.Recordset!Codigo
    frmAgenda.vCodvendedor = opcao
    frmAgenda.Show 1
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskdjs
    With Vendas.Recordset
        If .RecordCount > 0 Then
            If .AbsolutePosition > 0 Then
                itensgradeproduto.RecordSource = "select * from itensorc where codigo=" & !Codigo
                itensgradeproduto.Refresh
                dgrProdutos.Refresh
            End If
        End If
    End With
Exit Sub
skdjskdjs:
MsgBox Err.Description & "-" & Err.Number
Resume Next
End Sub

Private Sub DataGrid2_DblClick()
On Error GoTo skdjskdjs
If Cotacao.Recordset.AbsolutePosition > 0 Then
   Orcamento.TIPO = "Orçamento"
   Orcamento.CONSULTARAPIDA = Cotacao.Recordset!Codigo
   Orcamento.Show
End If
Exit Sub
skdjskdjs:
If Err.Number = 401 Then
    MsgBox "Voce está no modo de VISUALIZAÇÃO!!!"
Else
MsgBox Err.Description & "-" & Err.Number
End If
Resume Next
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
DataGrid2_DblClick
End If
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskdj

    
    
    lbTítulo.Caption = ""
    lbTítulo.Caption = "RESUMO DAS VENDAS DE " & vNomeVendedor
    If vConsultaIndependente <> "S" Then
        Vendas.RecordSource = "SELECT rtrim(ltrim(cast(max(dadosorc.codigocotacao) as varchar)))+ '-'+ rtrim(ltrim(cast(max(dadosorc.CodigoOrcamento) as varchar))) Sequencial , dadosorc.data,dadosorc.vendedor,dadosorc.codigo,DADOSORC.CODIGOVENDA,DADOSORC.FEITO,DADOSORC.cliente,DADOSORC.valor FROM DADOSORC WHERE dadosorc.RECEBIDO='S' and dadosorc.ControleCX='" & Cod_Controle_Caixa & "' and dadosorc.loja=" & Form1.lojaAtual.Recordset!Codigo & " AND dadosorc.CODVENDEDOR ='" & opcao & "' group by dadosorc.codigo,dadosorc.data,dadosorc.vendedor,DADOSORC.CODIGOVENDA, DADOSORC.FEITO, DADOSORC.cliente, DADOSORC.valor"
        Vendas.Refresh
    Else
        Vendas.RecordSource = "SELECT rtrim(ltrim(cast(max(dadosorc.codigocotacao) as varchar)))+ '-'+ rtrim(ltrim(cast(max(dadosorc.CodigoOrcamento) as varchar))) Sequencial,dadosorc.data,dadosorc.vendedor,dadosorc.codigo,DADOSORC.CODIGOVENDA,DADOSORC.FEITO,DADOSORC.cliente,DADOSORC.valor FROM DADOSORC  WHERE dadosorc.RECEBIDO='S' and dadosorc.data='" & Format(date, "m/d/yy") & "' and dadosorc.loja=" & Form1.lojaAtual.Recordset!Codigo & " AND dadosorc.CODVENDEDOR ='" & opcao & "' group by dadosorc.codigo,dadosorc.data,dadosorc.vendedor,DADOSORC.CODIGOVENDA, DADOSORC.FEITO, DADOSORC.cliente, DADOSORC.valor"
        Vendas.Refresh
    End If
    
    itensgradeproduto.Refresh

   With Vendas.Recordset
        If .AbsolutePosition > 0 Then
            If !Feito = "U" Then
               pgto.RecordSource = "select grupoforma, valor from pagtounif where codigo=" & !CodigoVenda & " AND NOTA =" & !Codigo
            Else
               pgto.RecordSource = "select grupoforma, valor from pagtoorc where codigo=" & Val(Text1)
            End If
            pgto.Refresh
                
        End If
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                    With pgto.Recordset
                         .MoveFirst
                         While Not .EOF
                            nTotalEfet = nTotalEfet + !valor
                            .MoveNext
                         Wend
                    End With
                    .MoveNext
            Wend
        End If
        TotalEfet = nTotalEfet
   End With


If vConsultaIndependente <> "S" Then
    Cotacao.RecordSource = "SELECT rtrim(ltrim(cast(max(dadosorc.codigocotacao) as varchar)))+ '-'+ rtrim(ltrim(cast(max(dadosorc.CodigoOrcamento) as varchar))) Sequencial, dadosorc.data,dadosorc.vendedor,dadosorc.codigo,dadosorc.cliente, sum(itensorc.total) - cast(dadosorc.desconto as int) valortotal FROM DADOSORC inner join itensorc on dadosorc.codigo=itensorc.codigo WHERE dadosorc.RECEBIDO='N'  and  dadosorc.data='" & Format(date, "m/d/yy") & "' and dadosorc.loja=" & Form1.lojaAtual.Recordset!Codigo & " AND dadosorc.CODVENDEDOR ='" & opcao & "' group by dadosorc.data,dadosorc.vendedor,dadosorc.codigo,dadosorc.desconto, dadosorc.cliente"
    Cotacao.Refresh
Else
    Cotacao.RecordSource = "SELECT rtrim(ltrim(cast(max(dadosorc.codigocotacao) as varchar)))+ '-'+ rtrim(ltrim(cast(max(dadosorc.CodigoOrcamento) as varchar))) Sequencial,dadosorc.data,dadosorc.vendedor,dadosorc.codigo, dadosorc.cliente, sum(itensorc.total) - cast(dadosorc.desconto as int) valortotal FROM DADOSORC inner join itensorc on dadosorc.codigo=itensorc.codigo WHERE dadosorc.RECEBIDO='N'  and  dadosorc.data='" & Format(date, "m/d/yy") & "' and dadosorc.loja=" & Form1.lojaAtual.Recordset!Codigo & " AND dadosorc.CODVENDEDOR ='" & opcao & "' group by dadosorc.data,dadosorc.vendedor,dadosorc.codigo,dadosorc.desconto, dadosorc.cliente"
    Cotacao.Refresh
End If
    Dim nTotalPend As Double
    With Cotacao.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                   nTotalPend = nTotalPend + !valortotal
                   .MoveNext
            Wend
         End If
    End With
    TotalPend = nTotalPend

Exit Sub
skdjskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
        nRet = VerificaAcesso("PermiteConsulta")
        If nRet = 0 Then
            MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
            Unload Me
            Exit Sub
        End If
End Sub

Private Sub Text1_Change()
On Error GoTo SDJSKJK
If Val(Trim(Text1)) > 0 Then
   With Vendas.Recordset
        If .AbsolutePosition > 0 Then
            If !Feito = "U" Then
               pgto.RecordSource = "select grupoforma, valor from pagtounif where codigo=" & !CodigoVenda & " AND NOTA =" & !Codigo
            Else
               pgto.RecordSource = "select grupoforma, valor from pagtoorc where codigo=" & Val(Text1)
            End If
            pgto.Refresh
            
        End If
   End With
End If

Exit Sub
SDJSKJK:
MsgBox Err.Description
Resume Next

End Sub

Private Sub TotalEfet_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub TotalPend_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub
