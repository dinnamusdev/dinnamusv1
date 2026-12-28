VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form Inventario 
   BackColor       =   &H00DDEEF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inventario"
   ClientHeight    =   8520
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11910
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Inventario.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8520
   ScaleWidth      =   11910
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Inventario.frx":1CFA
      Height          =   3580
      Left            =   120
      TabIndex        =   23
      Top             =   980
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   6324
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14481914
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
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "ÍTNES DO INVENTÁRIO << F7 >>"
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "codigobarra"
         Caption         =   "Codigo de Barra"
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
         DataField       =   "descricao"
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
         DataField       =   "cor"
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
      BeginProperty Column03 
         DataField       =   "tam"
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
      BeginProperty Column04 
         DataField       =   "qt"
         Caption         =   "Qt"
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
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1830,047
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   4905,071
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   989,858
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Adicionar Produto - F5"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   39
      Top             =   4680
      Width           =   3375
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   2
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   3135
      End
   End
   Begin VB.TextBox computador 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1995
      TabIndex        =   5
      Top             =   390
      Width           =   1260
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "datainicio"
      DataSource      =   "dadosinv"
      Height          =   330
      Left            =   6000
      TabIndex        =   7
      Top             =   390
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin VB.TextBox Text1 
      DataField       =   "codigo"
      DataSource      =   "dadosinv"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   0
      Left            =   480
      TabIndex        =   4
      Top             =   390
      Width           =   1275
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Index           =   4
      Left            =   10080
      TabIndex        =   30
      Top             =   390
      Width           =   1275
   End
   Begin VB.TextBox status 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   8430
      TabIndex        =   31
      Top             =   390
      Width           =   1000
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "Inventario.frx":1D14
      Height          =   1845
      Left            =   150
      TabIndex        =   12
      Top             =   5460
      Visible         =   0   'False
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   3254
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
      HeadLines       =   1
      RowHeight       =   15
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
      BeginProperty Column02 
         DataField       =   "loja"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3780,284
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   615,118
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "Inventario.frx":1D2B
      Height          =   1845
      Left            =   5910
      TabIndex        =   13
      Top             =   5460
      Visible         =   0   'False
      Width           =   5835
      _ExtentX        =   10292
      _ExtentY        =   3254
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "codicorprod"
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
         DataField       =   "tamanho"
         Caption         =   "Tam."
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
         DataField       =   "referencia"
         Caption         =   "Ref."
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
         DataField       =   "estoqueinicial"
         Caption         =   "Estoque"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   1695,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1574,929
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   975,118
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Zerar Estoque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   8520
      Picture         =   "Inventario.frx":1D3F
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   7560
      Width           =   1335
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Imprimir Inv."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   7080
      Picture         =   "Inventario.frx":43C1
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   7560
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00D9EEF2&
      Caption         =   "F4 - Apagar Item"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   9930
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4560
      Width           =   1815
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Consultar Inventário - F8"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   850
      Left            =   1920
      TabIndex        =   27
      Top             =   7470
      Width           =   3435
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   5
         Left            =   1560
         TabIndex        =   2
         Top             =   405
         Width           =   975
      End
      Begin VB.CommandButton btConsultaInv 
         BackColor       =   &H00DCF9FA&
         Height          =   450
         Left            =   2640
         Picture         =   "Inventario.frx":6883
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   285
         Width           =   630
      End
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   3
         Left            =   140
         TabIndex        =   1
         Top             =   405
         Width           =   1320
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Computador"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   1560
         TabIndex        =   38
         Top             =   195
         Width           =   1050
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   140
         TabIndex        =   37
         Top             =   200
         Width           =   600
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Processar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   5640
      Picture         =   "Inventario.frx":857D
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   7560
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Novo Inventário"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   360
      Picture         =   "Inventario.frx":AE14
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7560
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Quantidade Automatica - F6"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   735
      Left            =   3600
      TabIndex        =   24
      Top             =   4680
      Width           =   2700
      Begin VB.OptionButton Option2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Não"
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
         Height          =   240
         Left            =   1560
         TabIndex        =   10
         Top             =   330
         Width           =   1050
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Sim"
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
         Height          =   240
         Left            =   240
         TabIndex        =   9
         Top             =   330
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.TextBox Text1 
      DataField       =   "responsavel"
      DataSource      =   "dadosinv"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   1
      Left            =   3480
      TabIndex        =   6
      Top             =   390
      Width           =   2250
   End
   Begin MSAdodcLib.Adodc dadosinv 
      Height          =   330
      Left            =   2580
      Top             =   1635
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
      RecordSource    =   "select * from dadosinvent where codigo=null"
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
   Begin MSAdodcLib.Adodc itensinvent 
      Height          =   330
      Left            =   2580
      Top             =   1635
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
      RecordSource    =   "select * from itensinvent where codigoinventario=null"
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
   Begin MSAdodcLib.Adodc resultado 
      Height          =   330
      Left            =   2580
      Top             =   1635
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
      RecordSource    =   "select * from resultadoinv where codigoinvent=null"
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
   Begin MSAdodcLib.Adodc grade 
      Height          =   330
      Left            =   2580
      Top             =   1635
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   330
      Left            =   2580
      Top             =   1635
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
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
   Begin VB.TextBox CHAVEUNICA 
      Alignment       =   2  'Center
      DataField       =   "Codigo"
      DataSource      =   "produtos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2580
      TabIndex        =   28
      Top             =   1635
      Visible         =   0   'False
      Width           =   1080
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "Inventario.frx":D482
      Height          =   1545
      Left            =   150
      TabIndex        =   25
      Top             =   5760
      Width           =   11595
      _ExtentX        =   20452
      _ExtentY        =   2725
      _Version        =   393216
      BackColor       =   14481914
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "codbarra"
         Caption         =   "Cod.Barra"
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
         DataField       =   "descricao"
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
         DataField       =   "cor"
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
      BeginProperty Column03 
         DataField       =   "tam"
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
      BeginProperty Column04 
         DataField       =   "qtestoque"
         Caption         =   "Est.Atual"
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
         DataField       =   "qtinvet"
         Caption         =   "Invent."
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
      BeginProperty Column06 
         DataField       =   "qtdif"
         Caption         =   "Qt.Dif."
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
            ColumnWidth     =   1800
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4245,166
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1244,976
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   915,024
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "datafim"
      DataSource      =   "dadosinv"
      Height          =   360
      Left            =   10185
      TabIndex        =   20
      Top             =   5460
      Width           =   1545
      _ExtentX        =   2725
      _ExtentY        =   635
      _Version        =   393216
      PromptChar      =   "_"
   End
   Begin Crystal.CrystalReport relinv 
      Left            =   2580
      Top             =   1635
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Atualizar Estoque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   9960
      Picture         =   "Inventario.frx":D49A
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   7560
      Width           =   1455
   End
   Begin MSAdodcLib.Adodc MovEstoque 
      Height          =   330
      Left            =   2580
      Top             =   1635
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
      RecordSource    =   "select * from DadosMoviEstoque  where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensMovEstoque 
      Height          =   330
      Left            =   2580
      Top             =   1635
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
      RecordSource    =   "select * from ItensMovEstoque  where codigo=null"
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
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   800
      Left            =   2640
      Top             =   1680
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Resp. Inventario"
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
      Left            =   3840
      TabIndex        =   22
      Top             =   180
      Width           =   1335
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Computador"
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
      Left            =   2115
      TabIndex        =   33
      Top             =   180
      Width           =   1050
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Inicio do Inventário"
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
      Left            =   6030
      TabIndex        =   19
      Top             =   180
      Width           =   1560
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cod. Inventario"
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
      Left            =   480
      TabIndex        =   18
      Top             =   180
      Width           =   1245
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Itens Contados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   10080
      TabIndex        =   29
      Top             =   195
      Width           =   1305
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00800000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FF0000&
      BorderWidth     =   3
      Height          =   690
      Left            =   9870
      Top             =   165
      Width           =   1725
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   8640
      TabIndex        =   32
      Top             =   195
      Width           =   570
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00800000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FF0000&
      BorderWidth     =   3
      Height          =   690
      Left            =   8355
      Top             =   165
      Width           =   1155
   End
   Begin VB.Label Label12 
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      Height          =   885
      Left            =   120
      TabIndex        =   35
      Top             =   75
      Width           =   7935
   End
   Begin VB.Label Label10 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   150
      TabIndex        =   34
      Top             =   7440
      Width           =   11595
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00DCF9FA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Resultado do Inventario"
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
      Height          =   300
      Left            =   140
      TabIndex        =   26
      Top             =   5460
      Width           =   7335
   End
   Begin VB.Label Label8 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Height          =   885
      Left            =   8040
      TabIndex        =   36
      Top             =   75
      Width           =   3735
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00DCF9FA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Data do Processamento:"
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
      Height          =   300
      Left            =   7470
      TabIndex        =   21
      Top             =   5460
      Width           =   2700
   End
End
Attribute VB_Name = "Inventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim lConsulta As String

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjsdk

    If KeyCode = vbKeyF2 Then
        
    ElseIf KeyCode = vbKeyF3 Then
        
    ElseIf KeyCode = vbKeyF4 Then
        Command3_Click
    ElseIf KeyCode = vbKeyF5 Then
        Text1(2).SelLength = Len(Text1(2).Text)
        Text1(2).SetFocus
    ElseIf KeyCode = vbKeyF6 Then
        If Option1.Value = True Then
            Option1.SetFocus
        Else
            Option2.SetFocus
        End If
    ElseIf KeyCode = vbKeyF7 Then
        DataGrid1.SetFocus
    ElseIf KeyCode = vbKeyF8 Then
        Text1(3).SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        
    End If
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btConsultaInv_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command1_Click()
            On Error GoTo sjkskjsd
            Timer1.Enabled = False
            Text1(4) = 0
            dadosinv.Refresh
            
            With dadosinv.Recordset
                 .AddNew
                 !datainicio = Date
                 !datafim = Date
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 .Update
                 nCodigo = !codigo
            End With
            
            dadosinv.RecordSource = "select * from dadosinvent where codigo=" & nCodigo
            dadosinv.Refresh
            If dadosinv.Recordset.AbsolutePosition > 0 Then
               itensinvent.RecordSource = "select TOP 12 * from itensinvent where codigoinventario=" & dadosinv.Recordset!codigo & " and computador=" & Val(computador) & " ORDER BY IDUNICO DESC "
               itensinvent.Refresh
               resultado.RecordSource = "select TOP 12 * from resultadoinv where codigoinvent=" & dadosinv.Recordset!codigo
               resultado.Refresh
            End If
            dadosinv.Recordset.Update
            dadosinv.Recordset.MoveLast
            computador.SetFocus
            
Exit Sub
sjkskjsd:
MsgBox Err.Description
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command2_Click()
On Error GoTo sjdskd
   
    
    If itensinvent.Recordset.RecordCount <= 0 Then
        MsgBox "Não existe um inventário iniciado para poder ser processado.", vbInformation, "Automação DinnamuS"
        Command2.SetFocus
        Exit Sub
    End If
    
    
    Timer1.Enabled = False
    dadosinv.Recordset!feito = "S"
    dadosinv.Recordset.Update
    
    resultado.RecordSource = "select * from resultadoinv where codigoinvent=" & dadosinv.Recordset!codigo & " and loja=" & Form1.lojaAtual.Recordset!codigo
    resultado.Refresh
    With resultado.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                      .Delete
                      .MoveNext
            Wend
        End If
    End With
    
    itensinvent.RecordSource = "SELECT codigo, descricao, cor, tam, codigobarra, SUM(qt) AS QTCONTAGEM from itensinvent where codigoinventario=" & dadosinv.Recordset!codigo & " GROUP BY codigo, descricao,codigobarra, cor ,tam "
    itensinvent.Refresh
    
    With itensinvent.Recordset
          If .RecordCount > 0 Then
             .MoveFirst
             While Not .EOF
                   If Not IsNull(!codigo) Then
                       resultado.RecordSource = "select * from resultadoinv where codigo='" & !codigo & "' and codigoinvent=" & dadosinv.Recordset!codigo & " and loja=" & Form1.lojaAtual.Recordset!codigo
                       resultado.Refresh
                       If resultado.Recordset.RecordCount = 0 Then
                          grade.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE Codbarraint='" & !codigobarra & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                          grade.Refresh
                          If grade.Recordset.RecordCount > 0 Then
                             nEstoqueAtual = IIf(IsNull(grade.Recordset!estoqueinicial), 0, grade.Recordset!estoqueinicial)
                          Else
                             nEstoqueAtual = 0
                          End If
                          resultado.Recordset.AddNew
                          resultado.Recordset!codigoinvent = dadosinv.Recordset!codigo
                          resultado.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                          resultado.Recordset!codigo = !codigo
                          resultado.Recordset!descricao = !descricao
                          resultado.Recordset!QTESTOQUE = nEstoqueAtual
                          resultado.Recordset!qtinvet = !QTCONTAGEM
                          resultado.Recordset!COR = !COR
                          resultado.Recordset!tam = !tam
                          resultado.Recordset!codbarra = !codigobarra
                          resultado.Recordset.Update
                       Else
                          resultado.Recordset!qtinvet = resultado.Recordset!qtinvet + itensinvent.Recordset!QTCONTAGEM
                          resultado.Recordset.Update
                       End If
                   End If
                   .MoveNext
             Wend
             resultado.RecordSource = "select * from resultadoinv where codigoinvent=" & dadosinv.Recordset!codigo & " and loja=" & Form1.lojaAtual.Recordset!codigo
             resultado.Refresh
             If resultado.Recordset.RecordCount > 0 Then
                resultado.Recordset.MoveFirst
                While Not resultado.Recordset.EOF
                       
                       resultado.Recordset!QTDIF = resultado.Recordset!qtinvet - resultado.Recordset!QTESTOQUE
                       resultado.Recordset.Update
                       
                       resultado.Recordset.MoveNext
                Wend
                resultado.Recordset.MoveFirst
             End If
          End If
    End With
         
    Exit Sub
sjdskd:
    MsgBox Err.Description
    Resume Next
    
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command3_Click()
On Error GoTo skjsjksdk
    Timer1.Enabled = False
    itensinvent.RecordSource = "select * from itensinvent where codigoinventario=" & dadosinv.Recordset!codigo & " and computador=" & Val(computador) & " ORDER BY IDUNICO DESC "
    itensinvent.Refresh
    
    DataGrid1.Top = 75
    DataGrid1.Height = 7215
    DataGrid1.Caption = "ITENS DO INVENTÁRIO. <<Pressione ESC para fechar a grade>>"
    Command1.Enabled = False
    Command2.Enabled = False
    Command4.Enabled = False
    Command5.Enabled = False
    Command6.Enabled = False
    btConsultaInv.Enabled = False
    MsgBox "Selecione o item, e pressione DELETE para remove-lo da contagem", vbInformation, "Exclusão de Item"
    DataGrid1.SetFocus
Exit Sub
skjsjksdk:
MsgBox Err.Description
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command4_Click()
On Error GoTo dkjdfjk
    ret = relinv.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    relinv.ReportFileName = "inventario.rpt"
    relinv.SelectionFormula = "{resultadoinv.codigoinvent}=" & dadosinv.Recordset!codigo
    relinv.RetrieveDataFiles
    relinv.Action = 1
Exit Sub
dkjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command5_Click()
zerarestoque.fraFornecedor.Enabled = False
zerarestoque.fraProdutos.Enabled = False
zerarestoque.Show 1
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command6_Click()
On Error GoTo sksksj
        
        If MsgBox("Confirma a atualização dos dados do inventário   Nº " & Text1(0) & " ?", vbInformation + vbYesNo, "Processamento do Inventário") = vbNo Then
           Exit Sub
        End If
        If resultado.Recordset.RecordCount = 0 Then
           MsgBox "O inventário ainda não foi PROCESSADO", vbInformation, "Processamento do Inventário"
           Command2.SetFocus
           Exit Sub
        End If
        MovEstoque.Refresh
        ItensMovEstoque.Refresh
        
        With MovEstoque.Recordset ' Registrar movimentação
             .AddNew
             !codmov = "7"
             !nomemov = "Ajuste do Inventario - (Entrada)"
             !tipomov = "E"
             !Data = Date
             !feito = "S"
             .Update
             nCodInvEntrada = !codigo
             
             .AddNew
             !codmov = "8"
             !nomemov = "Ajuste do Inventario - (Saida)"
             !tipomov = "S"
             !Data = Date
             !feito = "S"
             .Update
             nCodInvSaida = !codigo
        End With
        
        With resultado.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                    grade.RecordSource = "select codigo,estoqueinicial,loja,PRECOCOMPRA,COR,TAMANHO, chaveunica from itensgradeproduto where chaveunica=" & !codigo & " and loja=" & Form1.lojaAtual.Recordset!codigo
                    grade.Refresh
                    If grade.Recordset.RecordCount > 0 Then
                        
                        If IsNull(grade.Recordset!estoqueinicial) = True Then
                            grade.Recordset!estoqueinicial = 0
                            grade.Recordset.Update
                        End If
                        
                        If grade.Recordset!estoqueinicial <> !qtinvet Then
                            If grade.Recordset!estoqueinicial < 0 Then
                                nCodigoMovEstoque = nCodInvEntrada
                                vcodmov = "7"
                                vnomemov = "Ajuste do Inventario - (Entrada)"
                                vtipomov = "E"
                                nQtEst = (grade.Recordset!estoqueinicial * -1) + !qtinvet
                            Else
                                If grade.Recordset!estoqueinicial > !qtinvet Then
                                    nCodigoMovEstoque = nCodInvSaida
                                    vcodmov = "8"
                                    vnomemov = "Ajuste do Inventario - (Saida)"
                                    vtipomov = "S"
                                    nQtEst = grade.Recordset!estoqueinicial - !qtinvet
                                 Else
                                    nCodigoMovEstoque = nCodInvSaida
                                    vcodmov = "7"
                                    vnomemov = "Ajuste do Inventario - (Entrada)"
                                    vtipomov = "E"
                                    nQtEst = !qtinvet - grade.Recordset!estoqueinicial
                                 End If
                            End If
                            With ItensMovEstoque.Recordset
                                 .AddNew
                                 !codigo = nCodigoMovEstoque
                                 !codprod = grade.Recordset!CHAVEUNICA
                                 !codmov = vcodmov
                                 !nomemov = vnomemov
                                 !tipomov = vtipomov
                                 !Data = Date
                                 !quantidade = nQtEst
                                 !Loja = Form1.lojaAtual.Recordset!codigo
                                 !preco = IIf(IsNull(grade.Recordset!precocompra), 0, grade.Recordset!precocompra)
                                 !Total = grade.Recordset!precocompra * grade.Recordset!estoqueinicial
                                 !codcor = IIf(IsNull(grade.Recordset!COR), "", grade.Recordset!COR)
                                 !codtam = IIf(IsNull(grade.Recordset!tamanho), "", grade.Recordset!tamanho)
                                 .Update
                             End With
                             grade.Recordset!estoqueinicial = !qtinvet
                             grade.Recordset.Update
                        End If
                    End If
                    .MoveNext
                Wend
            End If
        End With

dadosinv.Recordset!feito = "P"
dadosinv.Recordset.Update
dadosinv.RecordSource = "SELECT * FROM DADOSINVENT WHERE CODIGO=NULL"
dadosinv.Refresh
resultado.RecordSource = "select * from resultadoinv where codigoinvent=null"
resultado.Refresh
itensinvent.RecordSource = "select * from itensinvent where codigoinventario=null"
itensinvent.Refresh
computador.Text = ""
status.Text = ""
MsgBox "Inventário atualizado com sucesso", vbInformation, "Atualização do Inventário"

Exit Sub
sksksj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command6_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub computador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Text1(1).SetFocus
    End If

End Sub

Private Sub computador_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyDelete Then
        If MsgBox("Confirme a exclusão da do item : << " & itensinvent.Recordset!descricao & " >>", vbYesNo) = vbYes Then
           itensinvent.Recordset.Delete
           QuantInvt
           itensinvent.Refresh
        End If
    End If
    If KeyCode = vbKeyEscape Then
        DataGrid1.Top = 980
        DataGrid1.Height = 3580
        DataGrid1.Caption = "ÍTNES DO INVENTÁRIO << F7 >>"
        Command1.Enabled = True
        Command2.Enabled = True
        Command4.Enabled = True
        Command5.Enabled = True
        Command6.Enabled = True
        btConsultaInv.Enabled = True
        Text1(2).SetFocus
    End If
    'Atalhos KeyCode, Shift

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGRID5_KeyPress(KeyAscii As Integer)
On Error GoTo SKDJSKJS
If KeyAscii = 27 Then
   DBGRID5.Visible = False
   gradedeprodutos.Visible = False
   Text1(2).SetFocus
   Exit Sub
End If
If KeyAscii = 13 Then
        
        If Option2.Value = True Then
            nRet = InputBox("Informe a quantidade:", "Inventario", 1)
        End If
        itensinvent.Refresh
        With itensinvent.Recordset
            .AddNew
            !codigoinventario = dadosinv.Recordset!codigo
            !codigo = grade.Recordset!CHAVEUNICA
            !descricao = produtos.Recordset!Nome
            !codigobarra = Val(grade.Recordset!codbarraint)
            !COR = grade.Recordset!COR
            !tam = grade.Recordset!tamanho
            !computador = Val(computador)
            If Option2.Value = True Then
                !QT = nRet
            Else
                !QT = 1
            End If
            !Loja = Form1.lojaAtual.Recordset!codigo
            .Update
        End With
        QuantInvt
        Text1(2) = ""
        itensinvent.Refresh
        itensinvent.Recordset.MoveLast
        DBGRID5.Visible = False
        gradedeprodutos.Visible = False
        Text1(2).SetFocus
End If
Exit Sub
SKDJSKJS:
MsgBox Err.Description
End Sub

Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyRight Then
       gradedeprodutos.SetFocus
    End If
    If KeyCode = vbKeyBack Or KeyCode = vbKeyExecute Then
       Text1(2).SetFocus
    End If
    Atalhos KeyCode, Shift
     
End Sub

Private Sub DBGRID5_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo SJKDSK
    
    If lConsulta = "S" Then
       grade.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODIGO=" & Val(produtos.Recordset!CHAVEUNICA)
       grade.Refresh
    Else
        lConsulta = "S"
    End If

Exit Sub
SJKDSK:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
Command1.SetFocus
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Form_Load()
 lConsulta = "S"
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
On Error GoTo SKJDJKS
    If KeyAscii = 27 Then
       DBGRID5.Visible = False
       gradedeprodutos.Visible = False
       Text1(2).SetFocus
    End If
    If KeyAscii = 13 Then
        If Option2.Value = True Then
        nRet = InputBox("Informe a quantidade:", "Inventario", 1)
        End If
        itensinvent.Refresh
        With itensinvent.Recordset
              .AddNew
              !codigoinventario = dadosinv.Recordset!codigo
              !codigo = grade.Recordset!CHAVEUNICA
              !descricao = produtos.Recordset!Nome
              !codigobarra = Val(grade.Recordset!codbarraint)
              !COR = grade.Recordset!COR
              !tam = grade.Recordset!tamanho
              !computador = Val(computador)
              If Option2.Value = True Then
                !QT = nRet
              Else
                !QT = 1
              End If
              !Loja = Form1.lojaAtual.Recordset!codigo
              .Update
        End With
        QuantInvt
        Text1(2) = ""
        itensinvent.Refresh
        itensinvent.Recordset.MoveLast
        DBGRID5.Visible = False
        gradedeprodutos.Visible = False
        Text1(2).SetFocus
    End If
Exit Sub
SKJDJKS:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyLeft And gradedeprodutos.Col = 0 Then
       DBGRID5.SetFocus
    End If
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    computador.SetFocus
End If
End Sub

Private Sub Option1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dadosinv.Recordset.Update
   computador.SetFocus
End If
End Sub

Private Sub Option2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    If Index = 1 Then
       Timer1.Enabled = False
    ElseIf Index = 2 Then
            If Len(Trim(computador)) = 0 Then
                MsgBox "Informa o numero do computador", vbInformation, "Inventario"
                computador.SetFocus
                Timer1.Enabled = False
            Else
                Timer1.Enabled = True
            End If
    End If
End Sub

Private Sub btConsultaInv_Click()
On Error GoTo Erro
    If Len(Trim(Text1(3).Text)) > 0 Then
        If Len(Trim(Text1(5).Text)) > 0 Then
            dadosinv.RecordSource = "SELECT * FROM DADOSINVENT WHERE CODIGO =" & Val(Text1(3))
            dadosinv.Refresh
            If dadosinv.Recordset.AbsolutePosition > 0 Then
                QuantInvt
                computador.Text = Text1(5).Text
                itensinvent.RecordSource = "select * from itensinvent where codigoinventario=" & dadosinv.Recordset!codigo & " AND COMPUTADOR=" & Val(computador)
                itensinvent.Refresh
                resultado.RecordSource = "select * from resultadoinv where codigoinvent=" & dadosinv.Recordset!codigo
                resultado.Refresh
                Timer1.Enabled = True
                Text1(2).SetFocus
            Else
                MsgBox "Inventário não encontrado.", vbInformation, "DinnamuS"
            End If
        Else
            MsgBox "Informe o número do compudador a ser consultado.", vbInformation, "DinnamuS"
            Text1(5).SetFocus
            Text1(5).SelText = Len(Text1(5).Text)
        End If
    Else
        MsgBox "Digite o número do inventário.", vbInformation, "DinnamuS"
        Text1(5).SelText = Len(Text1(3).Text)
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo msdksjdk
    Dim vControle As Boolean
    
    
    If KeyAscii = 13 Then
       If Index = 1 Then
          Text1(2).SetFocus
          Timer1.Enabled = True
       End If
       If Index = 3 Then
          Text1(5).SetFocus
       End If
       If Index = 5 Then
          btConsultaInv.SetFocus
       End If
    End If
    
    If KeyAscii = 27 Then
       If Index = 2 And DBGRID5.Visible = True Then
           DBGRID5.Visible = False
           gradedeprodutos.Visible = False
       End If
    End If
    If KeyAscii = 13 And Index = 2 Then
                vControle = True
                Dim vCodigoBarras As String
                If Text1(2) Like "*#*" Then
                        grade.RecordSource = "select * from itensgradeproduto WHERE REFERENCIA ='" & Text1(2) & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                        grade.Refresh
                        If grade.Recordset.RecordCount > 0 Then
                           ncodproduto = grade.Recordset!codigo
                        Else
                           If grade.Recordset.RecordCount = 0 Then
                              grade.RecordSource = "select * from itensgradeproduto WHERE loja=" & Form1.lojaAtual.Recordset!codigo & " and codbarraint ='" & Val(Text1(2)) & "'"
                              grade.Refresh
                              If grade.Recordset.RecordCount > 0 Then
                                 ncodproduto = grade.Recordset!codigo
                                 vCodigoBarras = grade.Recordset!codbarraint
                              Else
                                 If grade.Recordset.RecordCount = 0 Then
                                    grade.RecordSource = "select * from itensgradeproduto WHERE loja=" & Form1.lojaAtual.Recordset!codigo & " and  codbarraforn ='" & Text1(2) & "'"
                                    grade.Refresh
                                    If grade.Recordset.RecordCount > 0 Then
                                       ncodproduto = grade.Recordset!codigo
                                       vCodigoBarras = grade.Recordset!codbarraforn
                                    Else
                                        produtos.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " and CODIGO=" & Val(Text1(2))
                                        produtos.Refresh
                                        If produtos.Recordset.RecordCount = 0 Then
                                           MsgBox "PRODUTO NÃO CADASTRADO"
                                        Else
                                            grade.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODIGO=" & produtos.Recordset!CHAVEUNICA
                                            grade.Refresh
                                            DBGRID5.Visible = True
                                            gradedeprodutos.Visible = True
                                            gradedeprodutos.SetFocus
                                            Exit Sub
                                        End If
                                        Text1(2) = ""
                                        Text1(2).SetFocus
                                        Exit Sub
                                    End If
                                 End If
                              End If
                           End If
                        End If
                        If Option2.Value = True Then
                          nRet = InputBox("Informe a quantidade:", "Inventario", 1)
                          If IsNumeric(nRet) = False Or Len(Trim(nRet)) <= 0 Then
                                vControle = False
                          End If
                        End If
                        lConsulta = "N"
                        produtos.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " and CHAVEUNICA=" & ncodproduto
                        produtos.Refresh
                        itensinvent.Refresh
                        If vControle = True Then
                            With itensinvent.Recordset
                                  .AddNew
                                  !codigoinventario = dadosinv.Recordset!codigo
                                  !codigo = grade.Recordset!CHAVEUNICA
                                  !descricao = produtos.Recordset!Nome
                                  If Len(Trim(vCodigoBarras)) > 0 Then
                                       !codigobarra = Val(vCodigoBarras)
                                  Else
                                       If IsNull(grade.Recordset!codbarraforn) = False Then
                                           !codigobarra = grade.Recordset!codbarraforn
                                       Else
                                           !codigobarra = grade.Recordset!codbarraint
                                       End If
                                  End If
                                  !COR = grade.Recordset!COR
                                  !tam = grade.Recordset!tamanho
                                  !computador = Val(computador)
                                  If Option2.Value = True Then
                                    !QT = nRet
                                  Else
                                    !QT = 1
                                  End If
                                  !Loja = Form1.lojaAtual.Recordset!codigo
                                  .Update
                            End With
                        End If
                        QuantInvt
                        Text1(2) = ""
                        itensinvent.Refresh
                        If itensinvent.Recordset.RecordCount > 0 Then
                           itensinvent.Recordset.MoveLast
                        End If
                        DBGRID5.Visible = False
                        gradedeprodutos.Visible = False
                        Text1(2).SetFocus
                                           
            End If
    End If
Exit Sub
msdksjdk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub QuantInvt()
On Error GoTo ssdjksdk


            cString = itensinvent.RecordSource
            itensinvent.RecordSource = "select sum(qt) as expr1 from itensinvent where codigoinventario=" & dadosinv.Recordset!codigo & " and computador=" & Val(computador)
            itensinvent.Refresh
            If IsNull(itensinvent.Recordset!EXPR1) Then
               Text1(4) = 0
            Else
               Text1(4) = itensinvent.Recordset!EXPR1
            End If
            itensinvent.RecordSource = cString

            
            
            Exit Sub
ssdjksdk:
MsgBox Err.Description
End Sub

Private Sub Text1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo SJKDJKSDJK

     If KeyCode >= 32 And Index = 2 And Not Text1(2) Like "*#*" And Len(Text1(2).Text) > 0 Then
        produtos.RecordSource = "SELECT CODIGO,CHAVEUNICA,UNIDADE,NOME FROM CADPRODUTO WHERE NOME LIKE '" & Text1(2) & "%' AND LOJA =" & Form1.lojaAtual.Recordset!codigo & " ORDER BY NOME"
        produtos.Refresh
        DBGRID5.Visible = True
        gradedeprodutos.Visible = True
     End If
     If KeyCode = vbKeyDown And DBGRID5.Visible = True Then
        DBGRID5.SetFocus
     End If
     Atalhos KeyCode, Shift
     
Exit Sub
SJKDJKSDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Timer1_Timer()
On Error GoTo skjsdjks
        If dadosinv.Recordset.AbsolutePosition > 0 Then
            QuantInvt
            itensinvent.RecordSource = "select TOP 10 * from itensinvent where codigoinventario=" & dadosinv.Recordset!codigo & " and computador=" & Val(computador) & " ORDER BY IDUNICO DESC "
            itensinvent.Refresh
    
            If itensinvent.Recordset.RecordCount > 0 Then
               itensinvent.Recordset.MoveLast
               
            End If
            dadosinv.Refresh
            If dadosinv.Recordset!feito = "P" Then
               
                   MsgBox "O Inventario foi ajustado com sucesso !!!!", vbInformation, "DinnamuS Inventario"
                   
                   If MsgBox("Deseja consultar o relatorio do inventário ?", vbYesNo + vbInformation, "Inventário") = vbYes Then
                      Command4_Click
                   End If
                   
                   
                   dadosinv.RecordSource = "select * from dadosinvent where codigo=null"
                   dadosinv.Refresh
                   itensinvent.RecordSource = "select * from itensinvent where codigoinventario=NULL"
                   itensinvent.Refresh
                   resultado.RecordSource = "select * from resultadoinv where codigoinvent=NULL"
                   resultado.Refresh
                   
            ElseIf dadosinv.Recordset!feito = "S" Then
                   MsgBox "Foi Iniciado o Ajuste do Inventario. É aconselhavel que não seja mais inserido produtos", vbInformation, "DinnamuS Inventario"
                   status = "Em Ajuste"
                   Timer1.Enabled = False
            Else
                   status = "Aberto"
            End If
         End If
            Exit Sub
skjsdjks:
            MsgBox Err.Description
End Sub


