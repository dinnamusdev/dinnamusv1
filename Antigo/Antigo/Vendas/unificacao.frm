VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form unificacao 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   -90
   ClientWidth     =   12000
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H0080FFFF&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   WindowState     =   2  'Maximized
   Begin VB.TextBox np 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   11025
      TabIndex        =   76
      Top             =   540
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox cfazatualizacao 
      Height          =   360
      Left            =   6555
      Locked          =   -1  'True
      TabIndex        =   75
      Text            =   "S"
      Top             =   585
      Visible         =   0   'False
      Width           =   315
   End
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "unificacao.frx":0000
      Height          =   2595
      Left            =   2400
      TabIndex        =   40
      Top             =   1320
      Visible         =   0   'False
      Width           =   5475
      _ExtentX        =   9657
      _ExtentY        =   4577
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   19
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
         Caption         =   "Listagem de Clientes"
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
            ColumnWidth     =   4860,284
         EndProperty
      EndProperty
   End
   Begin VB.TextBox Text3 
      Height          =   360
      Left            =   2460
      Locked          =   -1  'True
      TabIndex        =   74
      Text            =   "U"
      Top             =   570
      Width           =   315
   End
   Begin VB.TextBox docgerado 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   1695
      TabIndex        =   73
      Top             =   570
      Width           =   750
   End
   Begin VB.CommandButton estorno 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Estorno"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   210
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   69
      Top             =   8670
      Width           =   1140
   End
   Begin VB.CommandButton reimprimir 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Re&imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1350
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   68
      Top             =   8670
      Width           =   1140
   End
   Begin Crystal.CrystalReport carne 
      Left            =   5280
      Top             =   2640
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "carne.rpt"
      Destination     =   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox CPFCLIENTE 
      Height          =   315
      Left            =   9885
      TabIndex        =   67
      Top             =   975
      Width           =   1830
   End
   Begin MSComDlg.CommonDialog IMPRESSORA 
      Left            =   5205
      Top             =   2310
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "unificacao.frx":0014
      Height          =   3885
      Left            =   270
      TabIndex        =   41
      Top             =   4110
      Visible         =   0   'False
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   6853
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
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
         BeginProperty Column00 
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3420,284
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   659,906
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox MaskEdBox3 
      DataField       =   "data"
      DataSource      =   "data7"
      Height          =   300
      Left            =   2970
      TabIndex        =   65
      Top             =   6180
      Visible         =   0   'False
      Width           =   1545
      _ExtentX        =   2725
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox vlinformado 
      Height          =   300
      Left            =   5820
      TabIndex        =   60
      Top             =   7995
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox codpg 
      BackColor       =   &H00FFFFFF&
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
      Height          =   285
      Left            =   10290
      TabIndex        =   57
      Top             =   4275
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "unificacao.frx":0029
      Height          =   2520
      Left            =   7380
      TabIndex        =   53
      Top             =   4275
      Visible         =   0   'False
      Width           =   4365
      _ExtentX        =   7699
      _ExtentY        =   4445
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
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
      Caption         =   "Opções de Pagamento                "
      ColumnCount     =   2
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
         DataField       =   "Descricao"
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
         BeginProperty Column00 
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2954,835
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Cadastro Clientes - < F8 >"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6600
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   55
      Top             =   975
      Width           =   2475
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "unificacao.frx":003E
      Height          =   2445
      Left            =   270
      TabIndex        =   39
      Top             =   1680
      Width           =   11370
      _ExtentX        =   20055
      _ExtentY        =   4313
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      ColumnCount     =   10
      BeginProperty Column00 
         DataField       =   "nomevendedor"
         Caption         =   "Vend."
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
      BeginProperty Column02 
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
      BeginProperty Column03 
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
      BeginProperty Column04 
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
      BeginProperty Column05 
         DataField       =   "quantidade"
         Caption         =   "QT"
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
      BeginProperty Column06 
         DataField       =   "preco"
         Caption         =   "Preço"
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
      BeginProperty Column07 
         DataField       =   "descp"
         Caption         =   "% Desc"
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
      BeginProperty Column08 
         DataField       =   "descv"
         Caption         =   "$ Desc."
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
      BeginProperty Column09 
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
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2849,953
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column08 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column09 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1110,047
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Novo - F2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6675
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   8655
      Width           =   1245
   End
   Begin VB.TextBox Cotacao 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   11040
      TabIndex        =   50
      Top             =   75
      Width           =   735
   End
   Begin VB.TextBox TECLAENTER 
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
      Left            =   5130
      TabIndex        =   48
      Text            =   "S"
      Top             =   2505
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   5325
      Top             =   1980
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
   Begin MSDataListLib.DataCombo dbcombo3 
      Bindings        =   "unificacao.frx":0052
      DataField       =   "vendedor"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   4605
      TabIndex        =   47
      Top             =   2655
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   "DataCombo1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   225
      TabIndex        =   34
      Top             =   8325
      Visible         =   0   'False
      Width           =   5550
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "unificacao.frx":0066
      Height          =   3135
      Left            =   990
      TabIndex        =   42
      Top             =   3600
      Visible         =   0   'False
      Width           =   5850
      _ExtentX        =   10319
      _ExtentY        =   5530
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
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
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "unificacao.frx":0083
      Height          =   1800
      Left            =   255
      TabIndex        =   45
      Top             =   6195
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   3175
      _Version        =   393216
      BackColor       =   -2147483624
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
         DataField       =   "parcela"
         Caption         =   "Parcela"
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
         DataField       =   "Data"
         Caption         =   "Data"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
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
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2459,906
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2324,977
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid3 
      Bindings        =   "unificacao.frx":0097
      Height          =   1275
      Left            =   255
      TabIndex        =   44
      Top             =   4590
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   2249
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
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
         DataField       =   "codforma"
         Caption         =   "Cod"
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
         DataField       =   "grupoforma"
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
         DataField       =   "dias"
         Caption         =   "(+) Dias"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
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
            Locked          =   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   3030,236
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1649,764
         EndProperty
      EndProperty
   End
   Begin VB.TextBox consultacliente 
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
      Left            =   5580
      TabIndex        =   35
      Top             =   2460
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   10425
      Top             =   2970
   End
   Begin VB.TextBox estoque 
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
      Left            =   2700
      TabIndex        =   33
      Top             =   3000
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Estoque F12"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10560
      Picture         =   "unificacao.frx":00AB
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   4200
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox dbcombo1 
      DataField       =   "cliente"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2355
      TabIndex        =   31
      Top             =   975
      Width           =   4245
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codcliente"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   2
      Left            =   1680
      TabIndex        =   30
      Top             =   975
      Width           =   660
   End
   Begin VB.TextBox cPermiteDesconto 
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
      Left            =   5130
      TabIndex        =   29
      Text            =   "Text1"
      Top             =   2445
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox Text2 
      DataField       =   "ENTREGA"
      DataSource      =   "datPrimaryrs"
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
      Left            =   2670
      TabIndex        =   28
      Text            =   "Text2"
      Top             =   2985
      Visible         =   0   'False
      Width           =   2580
   End
   Begin VB.CommandButton Command10 
      Caption         =   "<F9>- End.Entrega"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   840
      TabIndex        =   27
      Top             =   2970
      Visible         =   0   'False
      Width           =   1830
   End
   Begin VB.CommandButton Command9 
      Caption         =   " Clientes F8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10560
      Picture         =   "unificacao.frx":04ED
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   4560
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.CommandButton Command5 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   7020
      Picture         =   "unificacao.frx":092F
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   5865
      Width           =   360
   End
   Begin VB.CommandButton Command2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7035
      Picture         =   "unificacao.frx":0A31
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   4260
      Width           =   345
   End
   Begin MSMask.MaskEdBox Perdescnota 
      DataField       =   "percdesc"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10125
      TabIndex        =   18
      Top             =   5535
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codvendedor"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   3
      Left            =   5025
      TabIndex        =   7
      Top             =   2595
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Apagar - F4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   9165
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   8655
      Width           =   1245
   End
   Begin MSMask.MaskEdBox totalmov 
      Height          =   960
      Left            =   8415
      TabIndex        =   49
      Top             =   7635
      Width           =   3270
      _ExtentX        =   5768
      _ExtentY        =   1693
      _Version        =   393216
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Apaga Item - <F11>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   7470
      TabIndex        =   5
      Top             =   4170
      Width           =   2400
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Gravar - F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7920
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   8655
      Width           =   1245
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10410
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   8655
      Width           =   1245
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigoorcamento"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   5
      Left            =   525
      TabIndex        =   1
      Top             =   2970
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryrs"
      Height          =   330
      Left            =   5310
      TabIndex        =   3
      Top             =   75
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   582
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "hora"
      DataSource      =   "datPrimaryrs"
      Height          =   350
      Left            =   7320
      TabIndex        =   11
      Top             =   75
      Width           =   720
      _ExtentX        =   1270
      _ExtentY        =   609
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   "hh:mm"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox DescNota 
      DataField       =   "desconto"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10140
      TabIndex        =   19
      Top             =   5970
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox totalbruto 
      DataField       =   "totalbruto"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10095
      TabIndex        =   21
      Top             =   5085
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox DescC 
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
      Left            =   5400
      TabIndex        =   36
      Text            =   "Text3"
      Top             =   2985
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.TextBox DescD 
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
      Left            =   5445
      TabIndex        =   37
      Text            =   "Text3"
      Top             =   2715
      Visible         =   0   'False
      Width           =   600
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   345
      Left            =   6015
      Top             =   2295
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
   Begin MSAdodcLib.Adodc data10 
      Height          =   330
      Left            =   3090
      Top             =   4965
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc data4 
      Height          =   330
      Left            =   3960
      Top             =   2910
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
      RecordSource    =   "select * from clientes where codigo = null order by nome "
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   4950
      Top             =   2745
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
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   0
      Left            =   5025
      TabIndex        =   43
      Top             =   2730
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   345
      Left            =   4260
      Top             =   3420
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
      RecordSource    =   "select * from pagtoorc where codigo is null"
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
   Begin MSAdodcLib.Adodc data7 
      Height          =   345
      Left            =   3375
      Top             =   3465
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
      RecordSource    =   "select * from parcorc where codigo is null"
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
   Begin VB.TextBox chaveidprod 
      DataField       =   "Codigo"
      DataSource      =   "data10"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4155
      TabIndex        =   46
      Top             =   2445
      Visible         =   0   'False
      Width           =   900
   End
   Begin MSAdodcLib.Adodc data3 
      Height          =   330
      Left            =   4605
      Top             =   1740
      Visible         =   0   'False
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
      RecordSource    =   "select * from vendedor order by nome"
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
   Begin MSAdodcLib.Adodc tabela 
      Height          =   360
      Left            =   3060
      Top             =   1875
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
      RecordSource    =   "select * from itensorc where codigo=null"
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
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   345
      Left            =   4740
      Top             =   2595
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
   Begin MSAdodcLib.Adodc data11 
      Height          =   345
      Left            =   4470
      Top             =   2610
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
      RecordSource    =   "select * from [TiposdePagamentos] WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc DadosMov 
      Height          =   360
      Left            =   5460
      Top             =   2580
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
      RecordSource    =   "select * from dadosmoviEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensMoviEstoque 
      Height          =   360
      Left            =   5175
      Top             =   2610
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
      RecordSource    =   "select * from ItensMovEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc data6 
      Height          =   360
      Left            =   2235
      Top             =   3000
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   360
      Left            =   2385
      Top             =   3960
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
      RecordSource    =   "select * from ARECEBER where codigo=null"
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
   Begin MSAdodcLib.Adodc cheques 
      Height          =   360
      Left            =   5040
      Top             =   2715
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
      RecordSource    =   "select * from cheques where chaveid=null"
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
   Begin MSAdodcLib.Adodc historico 
      Height          =   360
      Left            =   5460
      Top             =   2925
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
      RecordSource    =   "select * from moviSituCH where chaveunica=null"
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
   Begin MSAdodcLib.Adodc Cartoes 
      Height          =   390
      Left            =   5130
      Top             =   2835
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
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
      RecordSource    =   "select * from cartoes"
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
   Begin MSAdodcLib.Adodc DadosCartao 
      Height          =   435
      Left            =   4875
      Top             =   2670
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   767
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
      RecordSource    =   "select * from VendaCartao where idunico=null"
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
   Begin MSAdodcLib.Adodc dtParcelas 
      Height          =   330
      Left            =   2460
      Top             =   3060
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      RecordSource    =   "select * from ParcVendaCartao where CodigoId=null"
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
   Begin MSAdodcLib.Adodc feriados 
      Height          =   345
      Left            =   5220
      Top             =   2805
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
      RecordSource    =   "select * from feriados dataferiado=null"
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   345
      Left            =   6210
      Top             =   2280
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
      RecordSource    =   "select * from TabParcPagto where idunico=null"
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
   Begin MSMask.MaskEdBox vlAreceber 
      Height          =   300
      Left            =   5805
      TabIndex        =   61
      Top             =   8310
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   7995
      Top             =   1800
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
   Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
      Bindings        =   "unificacao.frx":0B33
      Height          =   315
      Left            =   9795
      TabIndex        =   62
      Top             =   1365
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   8070
      TabIndex        =   64
      Top             =   2025
      Visible         =   0   'False
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc baixarec 
      Height          =   360
      Left            =   4170
      Top             =   2955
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
      RecordSource    =   "select * from baixarec where codigo=null"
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   360
      Left            =   5640
      Top             =   2565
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
      RecordSource    =   "select * from abrircaixa where codigo=null"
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
   Begin MSAdodcLib.Adodc aliquotas 
      Height          =   345
      Left            =   6465
      Top             =   1935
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
      RecordSource    =   "select * from Aliquotas"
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
   Begin VB.CommandButton Command8 
      Caption         =   "<F7>- Lista formas de Pgto "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   255
      TabIndex        =   16
      Top             =   7995
      Width           =   2580
   End
   Begin MSAdodcLib.Adodc CANCELAMENTO 
      Height          =   360
      Left            =   4350
      Top             =   2835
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
      RecordSource    =   "select * from CANCELAMENTO where codigo=null"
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
   Begin VB.TextBox naofaz 
      Height          =   360
      Left            =   4635
      TabIndex        =   70
      Text            =   "Text3"
      Top             =   2265
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigovenda"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   4
      Left            =   6825
      TabIndex        =   56
      Top             =   2790
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigocotacao"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   1
      Left            =   6090
      TabIndex        =   54
      Top             =   3045
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSAdodcLib.Adodc notaunificadas 
      Height          =   435
      Left            =   2430
      Top             =   1905
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   767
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
      RecordSource    =   "select * from notasunificadas  where idunico=null"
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
   Begin MSAdodcLib.Adodc dadosunificacao 
      Height          =   435
      Left            =   4560
      Top             =   1995
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   767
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
      RecordSource    =   "select * from dadosunificacao  where docgerado=null"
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
   Begin MSAdodcLib.Adodc dadospgunif 
      Height          =   345
      Left            =   1380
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
      RecordSource    =   "select * from pagtounif where codigo is null"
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
   Begin MSAdodcLib.Adodc AdoCaixas 
      Height          =   330
      Left            =   840
      Top             =   2520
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
      RecordSource    =   "select * from caixa where 1>2"
      Caption         =   "AdoCaixas"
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
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "DOC Gerado"
      Height          =   255
      Index           =   6
      Left            =   255
      TabIndex        =   72
      Top             =   615
      Width           =   1815
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Unificaçao de Cotações"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   435
      Left            =   240
      TabIndex        =   71
      Top             =   60
      Width           =   4050
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "CPF"
      Height          =   255
      Index           =   3
      Left            =   9225
      TabIndex        =   66
      Top             =   1005
      Width           =   1815
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Tabela de Preço"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   7710
      TabIndex        =   63
      Top             =   1365
      Width           =   2085
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Saldo A Receber"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   4185
      TabIndex        =   59
      Top             =   8340
      Width           =   1620
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Valor Informado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   4200
      TabIndex        =   58
      Top             =   8025
      Width           =   1620
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   " <F12>  - Ler Cotação Nº"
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
      Height          =   285
      Left            =   8160
      TabIndex        =   51
      Top             =   105
      Width           =   2730
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   15
      Top             =   8670
      Width           =   12345
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   9075
      Left            =   11775
      Top             =   495
      Width           =   690
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8445
      Left            =   -840
      Top             =   510
      Width           =   1035
   End
   Begin VB.Label tipodocumento 
      BackStyle       =   0  'Transparent
      Caption         =   "Orçamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   420
      Left            =   1485
      TabIndex        =   38
      Top             =   2730
      Visible         =   0   'False
      Width           =   1995
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H80000007&
      Caption         =   "Descrição das Parcelas"
      ForeColor       =   &H0000FFFF&
      Height          =   345
      Left            =   255
      TabIndex        =   23
      Top             =   5865
      Width           =   7140
   End
   Begin VB.Label Label6 
      BackColor       =   &H00000000&
      Caption         =   "Total Bruto"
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
      Height          =   270
      Left            =   8760
      TabIndex        =   22
      Top             =   5100
      Width           =   2175
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      Caption         =   "Vlr. Desconto"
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
      Height          =   270
      Left            =   8580
      TabIndex        =   20
      Top             =   5985
      Width           =   2175
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      Caption         =   "<F6> % Desconto"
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
      Height          =   270
      Left            =   8025
      TabIndex        =   17
      Top             =   5550
      Width           =   2520
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Itens Escolhidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   345
      Left            =   255
      TabIndex        =   15
      Top             =   1380
      Width           =   3255
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente - <F10>"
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
      Index           =   5
      Left            =   240
      TabIndex        =   13
      Top             =   1020
      Width           =   1380
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Hora:"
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
      Height          =   240
      Index           =   2
      Left            =   6675
      TabIndex        =   12
      Top             =   120
      Width           =   510
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
      Height          =   255
      Index           =   4
      Left            =   1065
      TabIndex        =   9
      Top             =   2670
      Visible         =   0   'False
      Width           =   1125
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "TOTAL GERAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8430
      TabIndex        =   4
      Top             =   7365
      Width           =   3240
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data:"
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
      Height          =   240
      Index           =   1
      Left            =   4695
      TabIndex        =   2
      Top             =   120
      Width           =   495
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      Height          =   255
      Index           =   0
      Left            =   3360
      TabIndex        =   0
      Top             =   585
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   630
      Left            =   -225
      Top             =   -105
      Width           =   12345
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H80000012&
      Caption         =   "Forma de Pagamento"
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   270
      TabIndex        =   14
      Top             =   4290
      Width           =   7125
   End
End
Attribute VB_Name = "unificacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private saidagrade As Integer
Private GeraPrimeiro As Integer
Private GeraSegundo As Integer
Private naoletecla As Integer
Private NumRegSele As Integer
Public lFazLeitura  As Integer
Public vVaritCotacao As Variant
Public vInicioVenda As Boolean
Public vCodigoControleCX  As String 'Codigo de controle para a identificação dos lançamentos no caixa
 
Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                    Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub chaveidprod_Change()
On Error GoTo erkjek
    If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
    Else
        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica
    End If
    tabeladegrades.Refresh
    gradedeprodutos.Columns(0).Visible = False
    gradedeprodutos.Columns(1).Visible = False
    gradedeprodutos.Columns(2).Visible = False
    gradedeprodutos.Columns(3).Visible = False
    gradedeprodutos.Columns(4).Width = 1200
    gradedeprodutos.Columns(5).Width = 1000
    gradedeprodutos.Columns(6).Width = 1200
    gradedeprodutos.Columns(7).Width = 1200
    gradedeprodutos.Columns(6).NumberFormat = "0.00 "
    gradedeprodutos.Columns(6).Alignment = dbgRight
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

 

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

 

Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
   With data11.Recordset
         
        data11.Recordset.MoveFirst
        data11.Recordset.Find ("codigo='" & codpg & "'")
        If Not .EOF Then
           grdDataGrid.SetFocus
           SendKeys "{enter}"
           
        Else
           MsgBox "Codigo não encontrado"
        End If
   End With
End If
Exit Sub
sshsh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codpg_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjkdfkjdf
If KeyCode = 27 Then
    grdDataGrid.Visible = False
    dbgrid1.SetFocus
    codpg.Visible = False
    Exit Sub
End If
If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
   If data11.Recordset.RecordCount > 0 Then
      data11.Recordset.MoveFirst
   End If
   grdDataGrid.SetFocus
End If


Exit Sub
skjkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
Command9_Click

End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub Command11_Click()
        With datPrimaryRs.Recordset
        If .RecordCount > 0 Then
           If Not .BOF Then
            If .AbsolutePosition + 1 > 0 Then
                 cFeito = !feito
              Else
                 cFeito = "S"
              End If
           If cFeito = "N" Then
              MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
           Else
           If .AbsolutePosition + 1 <> 1 Then
           .MovePrevious
           End If
           End If
           Else
              .MoveFirst
           End If
        End If
        End With
End Sub

Private Sub Command11_KeyUp(KeyCode As Integer, Shift As Integer)
 If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

Private Sub Command12_Click()
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 Then
                    If !feito = "N" Then
                       MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
                    Else
                      .MoveFirst
                    End If
                 End If
            End With
End Sub

Private Sub Command12_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command13_Click()
With datPrimaryRs.Recordset
                 If .RecordCount > 0 Then
                    If !feito = "N" Then
                       MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
                    Else
                      .MoveLast
                    End If
                 End If
            End With

End Sub

Private Sub Command13_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command14_Click()
 With datPrimaryRs.Recordset
        If .RecordCount > 0 Then
           If Not .EOF Then
              If .AbsolutePosition + 1 > 0 Then
                 cFeito = !feito
              Else
                 cFeito = "S"
              End If
              
           If cFeito = "N" Then
              MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
           Else
            If .RecordCount <> .AbsolutePosition + 1 Then
             .MoveNext
             End If
           End If
           Else
              .MoveLast
           End If
        End If
        End With
End Sub

Private Sub Command14_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command2_Click()
On Error GoTo sjksjkd
             If data5.Recordset.AbsolutePosition > 0 Then
                
                
                With data7.Recordset
                     If data7.Recordset.AbsolutePosition > 0 Then
                     .MoveFirst
                     While Not .EOF
                     If !controle = data5.Recordset!controle Then
                        If data7.Recordset!Destino = "Cheques Recebidos" Then
                          ChequesOrc4.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Txtfields(0) & "'"
                          ChequesOrc4.datPrimaryRs.Refresh
                          If ChequesOrc4.datPrimaryRs.Recordset.RecordCount > 0 Then
                           
                             ChequesOrc4.datPrimaryRs.Recordset.MoveFirst
                             While Not ChequesOrc4.datPrimaryRs.Recordset.EOF
                                   ChequesOrc4.datPrimaryRs.Recordset.Delete
                                   ChequesOrc4.datPrimaryRs.Recordset.MoveNext
                             Wend
                          End If
                        End If
                        .Delete
                     End If
                     .MoveNext
                     Wend
                     
                     If .RecordCount > 0 Then
                        .MoveFirst
                     End If
                     End If
                End With
                data5.Recordset.Delete
                data5.Recordset.MoveNext
                
             End If
             Exit Sub
sjksjkd:
             MsgBox Err.Description
            Resume Next
         
             
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub Command3_Click()
On Error GoTo skjsjksd
          
              
                  
                  
                  
                  
                  
                  With data1.Recordset
                        If Len(!IDUNICO) > 0 Then
                          .Delete
                          
                          
                             data1.Refresh

                             If .RecordCount = 0 Then
                                .AddNew
                                !Codigo = Val(Txtfields(0))
                                .Update
                                data1.Refresh
                                
                             End If
                      
                        End If
                     ' If .RecordCount = 0 Then
                     '     .AddNew
                     '     !Codigo = txtFields(0)
                     '     .Update
                     '     Data1.Refresh
                     '     .MoveFirst
                     ' End If
                     ' End If
                  End With
               
          
                    totalmov = 0
                    totalbruto = 0
                    tabela.Refresh
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                         
                         totalbruto = totalmov
                         
                         
                         End If
                     End With
            Exit Sub
skjsjksd:
            MsgBox Err.Description
        
            Resume Next
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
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

 

Private Sub Command4_Click()
        If tipodocumento = "Orçamento" Then
          Cotacao.SetFocus
          Cotacao.SelStart = 0
          Cotacao.SelLength = Len(Cotacao)
        End If
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub Command5_Click()
            If data7.Recordset.AbsolutePosition + 1 > 0 Then
                data7.Recordset.Delete
                data7.Recordset.MoveNext
             End If
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command6_Click()
        MonthView1.Visible = True
        MonthView1.SetFocus
End Sub

Private Sub Command7_Click()
            cadclientes.Show 1
End Sub

Private Sub Command8_Click()
On Error GoTo Erro
If CCur(totalmov) > 0 Then
        If dbcombo1 = "** Consumidor **" Then
               data11.RecordSource = "select * from [TiposdePagamentos] where UPPER(DESCRICAO)='AVISTA' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
        Else
                data11.RecordSource = "select * from [TiposdePagamentos] where destino<>'Contas a Pagar' and destino<>'Cheques Emitidos' AND destino<>'Pagto Cartao' AND destino<>'Saida Caixa' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
        End If
        data11.Refresh
        grdDataGrid.Visible = True
        codpg.Visible = True
        codpg.SetFocus
Else
        MsgBox "Nao existe nenhum produto faturado !!!", vbCritical, "Orçamento"
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command9_Click()
            naofaz = "S"
            cadclientes.CODCONSULTA = Txtfields(2)
            cadclientes.Show 1
End Sub

Private Sub Command9_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

Private Sub Cotacao_KeyPress(KeyAscii As Integer)
On Error GoTo errork
If KeyAscii = 13 Then
    vInicioVenda = True
    If Len(Trim(Cotacao)) = 0 Then
        ConsultaOrc.Opcao = "U"
        ConsultaOrc.Show 1
        Exit Sub
    End If
   
   datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Cotacao)
   datPrimaryRs.Refresh
   
   
   With datPrimaryRs.Recordset
        
        If .RecordCount = 0 Then
           MsgBox "Cotação não cadastrada !!!!!"
           Cotacao = ""
        Else
           If datPrimaryRs.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo Then
              np = !Codigo
           End If
           If !feito = "U" And !recebido = "S" Then
              MsgBox "A nota informada " & vbCrLf & " JA FAZ PARTE DE UM UNIFICAÇÃO" & vbCrLf & " E NÃO PODE SE DIGITADA NOVAMENTE!!!!", vbInformation, "UNIFICAÇÃO"
              datPrimaryRs.RecordSource = "select * from dadosorc where 1>2"
              datPrimaryRs.Refresh
              'cmdAdd_Click
              Exit Sub
           End If
                    data1.RecordSource = "select * from Itensorc where codigo=" & !Codigo & "  ORDER BY IDUNICO"
                    data1.Refresh
                    If data1.Recordset.RecordCount > 0 Then
                       data1.Recordset.MoveFirst
                       While Not data1.Recordset.EOF
                            data1.Recordset!docgerado = docgerado
                            data1.Recordset!vendedor = datPrimaryRs.Recordset!CODVENDEDOR
                            data1.Recordset!nomevendedor = datPrimaryRs.Recordset!vendedor
                            data1.Recordset.Update
                            data1.Recordset.MoveNext
                       Wend
                    End If
                    
                   data1.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
                   data1.Refresh
                   notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(docgerado) & " and nota=" & datPrimaryRs.Recordset!Codigo
                   notaunificadas.Refresh
                   
                   With notaunificadas.Recordset
                        If .RecordCount = 0 Then
                           .AddNew
                           !docgerado = docgerado
                           !nota = datPrimaryRs.Recordset!Codigo
                           !vendedor = datPrimaryRs.Recordset!CODVENDEDOR
                           .Update
                        End If
                   End With
                   
                    tabela.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
                    tabela.Refresh
                    totalmov = 0
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                        totalbruto = totalmov
                         End If
                    End With
                    If datPrimaryRs.Recordset!LOJA <> Form1.lojaAtual.Recordset!Codigo Then
                       datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(np)
                       datPrimaryRs.Refresh
                       data1.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
                       data1.Refresh
                       
                       tabela.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
                       tabela.Refresh
                       totalmov = 0
                       With tabela.Recordset
                            If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                               .MoveFirst
                               While Not .EOF
                                     totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                                     .MoveNext
                               Wend
                               totalbruto = totalmov
                            End If
                       End With
                       
                       
                       
                    End If
          End If
   End With
   Cotacao = ""
   Cotacao.SetFocus
End If
Exit Sub
errork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Cotacao_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

End Sub

Private Sub Data9_Reposition()
 'GRADEPRODUTOS.RecordSource = "select * from itensgradeproduto where codigo='" & Data9.Recordset!Codigo & "'"
 '              GRADEPRODUTOS.Refresh
End Sub

Private Sub datPrimaryRs_Reposition()
            Exit Sub
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
               
                    
                 

               
               data7.RecordSource = "select * from parcunif where codigo='" & Txtfields(0) & "'"
               data7.Refresh
               
               data5.RecordSource = "select * from pagtoorc where codigo='" & Txtfields(0) & "'"
               data5.Refresh
               With data1.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       totalmov = 0
                       While Not .EOF
                                
                             totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                             .MoveNext
                       Wend
                       
                       If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                         If Len(Trim(DescNota)) = 0 Then
                           
                               DescNota = 0
                          
                         End If
                         totalmov = totalmov - DescNota
                       End If
                   Else
                        totalmov = 0
                   End If
               End With
               
            End If
Exit Sub
errobusca:
MsgBox Err.Description
Resume Next
End Sub

 

Private Sub cpfcliente_KeyPress(KeyAscii As Integer)
On Error GoTo skjdaskjd
        If KeyAscii = 13 Then
           data4.RecordSource = "SELECT * FROM CLIENTES WHERE CPF='" & Trim(cpfcliente) & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           data4.Refresh
           With data4.Recordset
                If .RecordCount = 0 Then
                    MsgBox "CPF não cadastrado !!!!!!", vbInformation
                    cpfcliente = ""
                Else
                    Txtfields(2) = !Codigo
                    dbcombo1 = !nome
                    Txtfields(2).SetFocus
                    SendKeys "{ENTER}"
                End If
           End With
        End If
Exit Sub
skjdaskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo1_GotFocus()

            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
               If Len(Trim(Txtfields(3))) = 0 Then
                  'MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
                 ' txtFields(3).SetFocus
               End If
            End If
            dbcombo1.SelStart = 0
            dbcombo1.SelLength = Len(dbcombo1)

   
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
          On Error GoTo errobusca
            If KeyAscii = 13 Then
               If dbcombo1 <> "** Consumidor **" And Len(dbcombo1) > 0 Then
                  If data4.Recordset.AbsolutePosition > 0 Then
                     dbgrid1.Refresh
                     dbgrid1.SetFocus
                     dbcombo1 = data4.Recordset!nome
                     
                     Txtfields(2) = data4.Recordset!Codigo
                     If Day(Date) = Day(data4.Recordset!NASC) And Month(Date) = Month(data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        Beep
                        Beep
                        Beep
                     End If
                     VerDuplicatas
                     dbgrid4.Visible = False
                      SendKeys "{home}"
                  End If
               Else
                  If Len(Trim(dbcombo1)) = 0 Then
                     dbcombo1 = "** Consumidor **"
                     Txtfields(2) = 0
                     dbgrid1.SetFocus
                     dbgrid4.Visible = False
                      SendKeys "{home}"
                     
                  Else
                     dbgrid1.SetFocus
                     dbgrid1.Col = 0
                     SendKeys "{right}" + "{left}"
                  End If
               End If
                
               
            End If
            Exit Sub
errobusca:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errodbcombo1keyup
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Cotacao.SetFocus
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
If Len(Trim(dbcombo1)) = 1 Then
   data4.Refresh
End If
            If KeyCode > 40 Then
               
               dbgrid4.Visible = True
               dbcombo1.SetFocus
               'With data4.Recordset
                  
                   data4.RecordSource = "select * from clientes where nome like '" & dbcombo1 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & "ORDER BY NOME"
                   data4.Refresh
                   
                   '.Find ("nome LIKE '" & dbcombo1 & "*'")
                   'If .EOF Then
                   '   MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   'End If
               'End With
              
               
               
            End If
            If KeyCode = vbKeyDown Then
               dbgrid4.SetFocus
            
            End If
            Exit Sub
            
errodbcombo1keyup:
            MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo1_LostFocus()
    
   'If Len(DBCombo1) > 0 Then
   '            Data4.Recordset.FindFirst ("nome='" & DBCombo1 & "'")
   ''            If Data4.Recordset.NoMatch Then
   '               MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
   '            Else
   '               txtFields(2) = Data4.Recordset!codigo
   '            End If
   '         End If
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Txtfields(3).SetFocus
            End If
End Sub

Private Sub DBCombo2_LostFocus()
            
            If Len(dbcombo2) > 0 Then
               Data2.Recordset.FindFirst ("nome='" & dbcombo2 & "'")
               If Data2.Recordset.NoMatch Then
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  Txtfields(1) = Data2.Recordset!sigla
               End If
            End If
           
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Cotação" Then
                 If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                  SendKeys "{left}"
                  dbgrid1.SetFocus
               Else
                  Txtfields(2).SetFocus
                  Txtfields(2).SelLength = Len(Txtfields(2))
               End If
            End If
End Sub

Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Cotacao.SetFocus
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub DBCombo3_LostFocus()
            
            If Len(dbcombo3) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("nome='" & dbcombo3 & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  Txtfields(3) = data3.Recordset!Codigo
               End If
            End If
           
End Sub

 
Private Sub DBGrid1_Click()
On Error GoTo skjdksj
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
            End If
Exit Sub
skjdksj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_Error(ByVal DataError As Integer, Response As Integer)
If DataError = 16389 Then
   Response = 0
End If


End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjdjkdkj
With data1.Recordset
     If .RecordCount = 0 Then
        .AddNew
        !Codigo = Val(Txtfields(0))
        !docgerado = docgerado
        .Update
        .MoveFirst
     End If
End With

Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo errocampo
Dim vCodLoja As String
            If KeyAscii = 27 Then
               KeyAscii = 0
               cmdClose_Click
               Exit Sub
            End If
            
            If (dbgrid1.Col = 7 Or dbgrid1.Col = 8) And KeyAscii = 13 Then
               With data1.Recordset
                       With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                        If dbgrid1.Col = 7 Then
                        If Not IsNull(!Precooriginal) Then
                           nPrecoProduto = !Precooriginal
                           nTotalSemDesconto = nPrecoProduto * !quantidade
                           nPerc = !descp / 100
                           nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                           !descv = nDesconto
                           !Total = nDesconto
                           .Update
                        End If
                        End If
                        If dbgrid1.Col = 8 Then
                              nPercv = Round((100 * !descv) / !Total, 2)
                             !descp = nPercv
                             !Total = (!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv)
                             .Update
                        End If
                    
               End With
            
            End If
            
            If dbgrid1.Col = 7 And KeyAscii = 13 Then
               
               
               nPrecoOriginal = data1.Recordset!Precooriginal
               nPrecoAtual = data1.Recordset!Preco
               If nPrecoAtual > nPrecoOriginal Then
                  If data1.Recordset.AbsolutePosition + 1 > 0 Then
                     data1.Recordset!Total = data1.Recordset!quantidade * data1.Recordset!Preco
                     data1.Recordset.Update
                  End If
                    tabela.RecordSource = "Select * from itensorc where codigo=" & Val(Txtfields(0))
                    tabela.Refresh
                    totalmov = 0
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                         totalbruto = totalmov
                         End If
                     End With
               End If
            End If
            If KeyAscii = 13 And (dbgrid1.Col = 0) Then
                        Exit Sub
                          With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                           cCodVendedor = data1.Recordset!nomevendedor
                           vCodLoja = Form1.lojaAtual.Recordset!Codigo
                           notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(docgerado) & " and vendedor=" & Val(cCodVendedor)
                           notaunificadas.Refresh
                                   If notaunificadas.Recordset.RecordCount = 0 Then
                                    'MsgBox "Não é possivel incluir produtos no codigo do vendedor. Não existe cotação dele unificada", vbCritical, "Unificação"
                                   'Exit Sub
                                Else
                                    nCodigoNotaUnificada = notaunificadas.Recordset!nota
                                End If
                           data3.RecordSource = "select * from vendedor where codigo='" & cCodVendedor & "' AND LOJA=" & vCodLoja
                           data3.Refresh
                           With data3.Recordset
                                If data3.Recordset.RecordCount > 0 Then
                                   data1.Recordset!nomevendedor = !nome
                                   data1.Recordset!vendedor = cCodVendedor
                                   data1.Recordset!Codigo = nCodigoNotaUnificada
                                   data1.Recordset.Update
                                   SendKeys "{right}"
                                Else
                                   'MsgBox "Vendedor NÃO CADASTRADO", vbCritical, "Unificação"
                                   'Exit Sub
                                End If
                           End With
                           
            End If
            If KeyAscii = 13 And (dbgrid1.Col = 1) Then
                Exit Sub
               cCodBarra = data1.Recordset!descricao
                          vCodLoja = CStr(data1.Recordset!LOJA)
                          With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                           If IsNull(data1.Recordset!descricao) Then
                              SendKeys "{right}"
                              Exit Sub
                           End If
                           If Len(Trim(data1.Recordset!descricao)) = 0 Then
                              SendKeys "{right}"
                              Exit Sub
                           End If
   
                          If Trim(data1.Recordset!descricao) Like "*#*" Then
                                ncodproduto = 0
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND loja=" & vCodLoja
                                tabeladegrades.Refresh
                                If tabeladegrades.Recordset.RecordCount > 0 Then
                                   ncodproduto = tabeladegrades.Recordset!Codigo
                                Else
                                   If tabeladegrades.Recordset.RecordCount = 0 Then
                                     tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & data1.Recordset!descricao & "' AND loja=" & vCodLoja
                                     tabeladegrades.Refresh
                                       
                                      If tabeladegrades.Recordset.RecordCount > 0 Then
                                         ncodproduto = tabeladegrades.Recordset!Codigo
                                      Else
                                         If tabeladegrades.Recordset.RecordCount = 0 Then
                                            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & data1.Recordset!descricao & "' AND loja=" & vCodLoja
                                            tabeladegrades.Refresh
                                            If tabeladegrades.Recordset.RecordCount > 0 Then
                                               ncodproduto = tabeladegrades.Recordset!Codigo
                                            Else
                                               If tabeladegrades.Recordset.RecordCount = 0 Then
                                                  If Len(Trim(data1.Recordset!descricao)) < 10 Then
                                                     data10.RecordSource = "select * from cadproduto where loja=" & vCodLoja & " and codigo=" & Val(data1.Recordset!descricao)
                                                     data10.Refresh
                                                     With data10.Recordset
                                                         If .RecordCount = 0 Then
                                                            MsgBox "Produto não cadastrado", vbCritical, "Estoque"
                                                            Exit Sub
                                                          End If
                                                          tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & vCodLoja
                                                          tabeladegrades.Refresh
                                                          gradedeprodutos.Columns(0).Visible = False
                                                          gradedeprodutos.Columns(1).Visible = False
                                                          gradedeprodutos.Columns(2).Visible = False
                                                          gradedeprodutos.Columns(3).Visible = False
                                                          gradedeprodutos.Columns(4).Width = 1200
                                                          gradedeprodutos.Columns(5).Width = 1000
                                                          gradedeprodutos.Columns(6).Width = 1200
                                                          gradedeprodutos.Columns(7).Width = 1200
                                                          gradedeprodutos.Columns(6).NumberFormat = "0.00 "
                                                          gradedeprodutos.Columns(6).Alignment = dbgRight
                                                          gradedeprodutos.Visible = True
                                                          gradedeprodutos.SetFocus
                                                          gradedeprodutos.Caption = "<< " & !nome & " >>"
                                                          TECLAENTER = "N"
                                                           SendKeys "{DOWN}"
                                                           Exit Sub
                                                        End With
                                                     Else
                                                         MsgBox "Produto não cadastrado", vbCritical, "Estoque"
                                                         Exit Sub
                                                     End If
                                                  End If
                                               End If
                                         Else
                                         
                                         End If
                                       End If
                                   End If
                                End If
                                      
                                      cnomecorp = tabeladegrades.Recordset!COR
                                      ccodtamp = tabeladegrades.Recordset!tamanho
                                      ncodChaveid = tabeladegrades.Recordset!chaveunica
                                      nprecop = tabeladegrades.Recordset!Venda
                                      nprecooriginalp = tabeladegrades.Recordset!Venda
                                      crefp = tabeladegrades.Recordset!codbarraint
                                      ntotalp = tabeladegrades.Recordset!Venda
                                      
                                      data10.RecordSource = "select * from cadproduto where loja=" & vCodLoja & " and chaveunica=" & ncodproduto
                                      data10.Refresh
                                      data10.Recordset.MoveFirst
                                      cicmsp = data10.Recordset!CodAliquota
                                      If Not IsNull(data10.Recordset!unidade) Then
                                         nunidadep = data10.Recordset!unidade
                                      End If
                                 With data1.Recordset
                                      .Update
                                      !CodProd = ncodChaveid
                                      !descricao = data10.Recordset!nome
                                      !codcor = ccodcorp
                                      !nomecor = cnomecorp
                                      !codtam = ccodtamp
                                      !Preco = nprecop
                                      !Precooriginal = nprecooriginalp
                                      !ref = crefp
                                      !ICMS = cicmsp
                                      !quantidade = 1
                                      !LOJA = Form1.lojaAtual.Recordset!Codigo
                                      If Not IsNull(cunidadep) Then
                                         !unidade = cunidadep
                                      End If
                                      !Total = ntotalp
                                      data1.Recordset.Update
                                      SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                                 End With
                             
                          Else
                              KeyAscii = 0
                              estoque = "S"
                              DBGRID5.Visible = True
                              Text1.Visible = True
                              Text1 = data1.Recordset!descricao
                             
                              data10.RecordSource = "select codigo,chaveunica,nome,loja,unidade from CadProduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                              data10.Refresh

                              gradedeprodutos.Visible = True
                              NumRegSele = 0
                              
                              Text1.SetFocus
                              
                              SendKeys "{end}"
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & vCodLoja
                                tabeladegrades.Refresh
                                gradedeprodutos.Columns(0).Visible = False
                                gradedeprodutos.Columns(1).Visible = False
                                gradedeprodutos.Columns(2).Visible = False
                                gradedeprodutos.Columns(3).Visible = False
                                gradedeprodutos.Columns(4).Width = 1200
                                gradedeprodutos.Columns(5).Width = 1000
                                gradedeprodutos.Columns(6).NumberFormat = "0.00 "
                                gradedeprodutos.Columns(6).Alignment = dbgRight
                                gradedeprodutos.Columns(6).Width = 1200
                                gradedeprodutos.Columns(7).Width = 1200

                          End If
                    
               End If
               If KeyAscii = 13 Then
                 If dbgrid1.Col > 7 Then
                        If IsNull(data1.Recordset!descricao) Then
                            SendKeys "{home}"
                            Exit Sub
                        End If
                        If Len(Trim(data1.Recordset!descricao)) = 0 Then
                            MsgBox data1.Recordset.RecordCount
                            data1.Recordset.Delete
                            data1.Recordset.MoveNext
                            Exit Sub
                        End If
                        SendKeys "{home}" + "{down}"
                     ElseIf dbgrid1.Col > 0 Then
                        SendKeys "{right}"
                     End If
                End If
Exit Sub

errocampo:
MsgBox Err.Description
If Err.Number = 524 Then
MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
SendKeys "{0}"
End If
Resume Next
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
'On Error GoTo errocampo
 If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF11 Then
                    Command3_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   
            End If
Else
   naoletecla = 0
End If



                   
 
           
             'if KeyCode = 13 Then
             '   If dbgrid1.Col = 5 Then
             '      tabeladegrades.RecordSource = "select * from itensgradeproduto"
             '      tabeladegrades.Refresh
            '       tabeladegrades.Recordset.Find ("REFERENCIA='" & data1.Recordset!ref & "'")
             '      data1.Recordset.Update
           '        If tabeladegrades.Recordset!estoqueinicial < data1.Recordset!Quantidade Then
           '           MsgBox "Quantidade em estoque insuficiente para transação", vbCritical, "Orçamento"
           '
            '          data1.Recordset!Quantidade = 0
            '          data1.Recordset.Update
            '          Exit Sub
            '       Else
            '        '  SendKeys "{RIGHT}"
            '       End If
            '    End If
              If KeyCode = 13 Then
               With data1.Recordset
                    If dbgrid1.Col >= 2 Then
                    If .AbsolutePosition + 1 > 0 Then
                        
                        If Not IsNull(!quantidade) And Not IsNull(!Preco) Then
                        
                          !Total = (!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv)
                          .Update
                        End If
                    End If
                    
                    End If
               End With
            End If
            '
                    'tabela.RecordSource = "Select * from itensorc where codigo=" & Val(txtFields(0))
                    'tabela.Refresh
                    tabela.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
                    tabela.Refresh

                    totalmov = 0
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                        totalbruto = totalmov
                         End If
                    End With
                         
           '              data4.Refresh
           '              If data4.Recordset.RecordCount = 0 Then
            '                Exit Sub
             '            End If
             '            data4.Recordset.MoveFirst
             '
             '            data4.Recordset.Find ("codigo='" & txtFields(2) & "'")
             '            If Not data4.Recordset.EOF Then
             '               nSalarioAtual = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
              '              If Val(totalmov) > nSalarioAtual Then
              '                 MsgBox "Ultrapassou o limite de compra"
               '                data1.Recordset.Delete
                '               If .AbsolutePosition + 1 > 0 Then
                '                  .Edit
                '                  !Total = !Quantidade * !preco
                '               End If
                '               data1.Recordset.Update
                '
                '               tabela.RecordSource = "Select * from itensorc where codigo='" & txtFields(0) & "'"
                '               tabela.Refresh
                '               totalmov = 0
                '               With tabela.Recordset
                '                    If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                 '                      .MoveFirst
                 '                      While Not .EOF
                 '                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                 '                               .MoveNext
                 '                      Wend
                '                       totalbruto = totalmov
                 '                   End If
                '
                  '              End With
                  '          End If
                  '
                  '        End If
                  '    End With
              ' End With
              ' End If
Exit Sub

errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   
Else
   MsgBox Err.Number & " - " & Err.Description
End If

End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo djdfkjdf

        data1.Recordset!Codigo = Txtfields(0)
        data1.Recordset!docgerado = docgerado
        
        Exit Sub
djdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid2_GotFocus()
 If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
            End If
End Sub

Private Sub dbgrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

 

 
Private Sub DBGrid2_OnAddNew()
 data7.Recordset!Codigo = Txtfields(0)
End Sub

Private Sub DBGrid3_dblClick()
            If data5.Recordset.AbsolutePosition > 0 Then
               If data5.Recordset!Destino = "Cheques Recebidos" Then
                  ChequesOrc4.Show 1
                  naofaz = "S"
               End If
            End If
            
End Sub

Private Sub DBGrid3_GotFocus()
'On Error GoTo EOROIRK
' If DatPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
'            If Len(Trim(txtFields(3))) = 0 Then
'               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
'               txtFields(3).SetFocus
'            Else
'                If CCur(totalmov) = 0 Then
'                   MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
'                   dbgrid1.SetFocus
'                End If
'            End If
'
'            End If
'            Exit Sub
'EOROIRK:
'            MsgBox Err.Description

End Sub
 
Private Sub DBGrid3_KeyPress(KeyAscii As Integer)
            On Error GoTo msgErroGrades
            If KeyAscii = 13 Then
               If dbgrid3.Col < 3 Then
                  SendKeys "{right}"
               Else
                  SendKeys "{home}" + "{down}"
               End If
            End If
              If KeyAscii = 13 And dbgrid3.Col = 3 Then
                     
                    ntotalavista = 0
                    data5.Recordset.Update
                    data5.Recordset.Requery
                    If data5.Recordset.RecordCount > 0 Then
                       data5.Recordset.MoveLast
                    End If
                 
                    
                    If data5.Recordset.AbsolutePosition + 1 > 0 Then
                       nDias = data5.Recordset!dias
                    Else
                       nDias = 0
                    End If
                    If data5.Recordset.AbsolutePosition + 1 = 0 Or data5.Recordset.RecordCount = 0 Then
                       Exit Sub
                    End If
                    data7.Recordset.MoveFirst
                    data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                    If data7.Recordset.EOF Then
                    If data7.Recordset.RecordCount > 0 Then
                        data7.Recordset.MoveLast
                        nParc = data7.Recordset!parcela + 1
               
                    Else
                        nParc = 1
                    End If
                    Else
                       nParc = data7.Recordset!parcela
                    End If
                    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo=" & data5.Recordset!idforma
                    tabparcelas.Refresh
                    
                    While Not tabparcelas.Recordset.EOF
                   
                      With data7.Recordset
                           .MoveFirst
                            data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                             cTipoDoc = !tipodoc
                             cDestino = !Destino
                             If .EOF Then
                               .AddNew
                               
                             Else
                                .Delete
                                .AddNew
                             
                             End If
                             nValorParcelado = data5.Recordset!VALOR
                             
                             nDias = Val(tabparcelas.Recordset!dias)
                             If nDias = 0 Then
                                nDias = data5.Recordset!dias
                             End If
                             nPerc = tabparcelas.Recordset!percentual
                             
                             !Codigo = Txtfields(0)
                             !parcela = nParc
                             
                             !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                             
                             !VALOR = nValorParcelado * Val(nPerc) / 100
                             !tipodoc = cTipoDoc
                             !Destino = cDestino
                             
                             '!valor = Data5.Recordset!valor
                             !controle = data5.Recordset!controle
                             nParc = nParc + 1
                             data7.Recordset.Update
                        End With
                        tabparcelas.Recordset.MoveNext
                     Wend
                  End If
             
            If KeyAscii = 13 And dbgrid3.Col = 0 Then
               
               With ConsPagamentos.datPrimaryRs.Recordset
                    
                    data5.Recordset.Update
                   
                   
                    
                    
                    If Not IsNull(data5.Recordset!controle) Then
                      
                    End If
                    ntotalavista = 0
                    
                    If data5.Recordset.RecordCount > 0 Then
                       
                       
                       data5.Recordset.MoveFirst
                    While Not data5.Recordset.EOF
                            
                             ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!VALOR), 0, data5.Recordset!VALOR)
                          
                          data5.Recordset.MoveNext
                    Wend
                      .MoveLast
               
                    
                    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
                       data5.Recordset.MoveLast
                     End If
                     
                     .MoveFirst
                    .Find ("codigo='" & data5.Recordset!codforma & "'")
                
                    If .EOF Then
                       MsgBox "Forma de pagamento não cadastrada", vbCritical, "Orçamento"
                       
                       data5.Recordset!forma = " "
                       data5.Recordset!dias = 0
                       data5.Recordset.Update
                    Else
                       data11.Recordset.Find ("codigo='" & data5.Recordset!codforma & "'")
                       grdDataGrid.Visible = True
                       SendKeys "{enter}"
                       grdDataGrid.Visible = False
                       Exit Sub
                       
                       data5.Recordset!GRUPOFORMA = !descricao
                       data5.Recordset!forma = !GRUPOFORMA
                       data5.Recordset!dias = 0
                       data5.Recordset!VALOR = totalmov - ntotalavista
                       data5.Recordset!datafat = Date
                       cControle = Mid(Time, 7, 2)
                       data5.Recordset!controle = cControle
                       data5.Recordset.Update
                       ConsPagamentos.tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
                       ConsPagamentos.tabparcelas.Refresh
                       nValorParcelado = totalmov - ntotalavista
                       If data7.Recordset.RecordCount > 0 Then
                          data7.Recordset.MoveLast
                          nParc = data7.Recordset!parcela + 1
                       Else
                          nParc = 1
                       End If

                       cFoiCheque = IIf(IsNull(ConsPagamentos.datPrimaryRs.Recordset!utilizacheque) = True, "N", ConsPagamentos.datPrimaryRs.Recordset!utilizacheque)
                       With ConsPagamentos.tabparcelas.Recordset
                            If .RecordCount > 0 Then
                               ConsPagamentos.tabparcelas.Recordset.MoveFirst
                               While Not .EOF
                                   'f SemTemPrazoDefinido() = True Then
                                       nDias = Val(!dias)
                                   
                                       nPerc = !percentual
                                       cTipo = "" ' Duplicata normal
                                       If IsNull(ConsPagamentos.datPrimaryRs.Recordset!contaclient) = False Then
                                          If ConsPagamentos.datPrimaryRs.Recordset!contaclient = "S" Then
                                              cTipo = "CC"
                                          End If
                                       End If
                                       If IsNull(ConsPagamentos.datPrimaryRs.Recordset!utilizacheque) = False Then
                                          If ConsPagamentos.datPrimaryRs.Recordset!utilizacheque = "S" Then
                                              cTipo = "CH"
                                          End If
                                       End If
                                        
                                     
                                        
                                        With data7.Recordset
                                            .AddNew
                                            
                                            
                                            !Codigo = Txtfields(0)
                                            !parcela = nParc
                                            !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                                            !VALOR = nValorParcelado * Val(nPerc) / 100
                                            !controle = data5.Recordset!controle
                                            !TIPO = cTipo
                                            data7.Recordset.Update
                                        End With
                                     
                                     If cTipo = "CH" Then
                                           cFoiCheque = "S"
                                           ChequesOrc4.datPrimaryRs.Recordset.AddNew
                                           
                                           ChequesOrc4.datPrimaryRs.Recordset!orc = docgerado
                                           ChequesOrc4.datPrimaryRs.Recordset!parcela = nParc
                                           ChequesOrc4.datPrimaryRs.Recordset!depositar = DateAdd("d", Val(nDias), MaskEdBox1)
                                           ChequesOrc4.datPrimaryRs.Recordset!emissao = Date
                                           ChequesOrc4.datPrimaryRs.Recordset!VALOR = nValorParcelado * Val(nPerc) / 100
                                           ChequesOrc4.datPrimaryRs.Recordset.Update
                                        
                                         
                                     End If
                                     'End If
                                     .MoveNext
                                     nParc = nParc + 1
                               Wend
                               If cFoiCheque = "S" Then
                                  ChequesOrc4.Show 1
                               End If
                            End If
                       End With
                       
                       End If
                    End If
               End With
            End If
            Exit Sub
msgErroGrades:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   'Data5.Recordset.MoveLast
   'Data5.UpdateRecord

End If

End Sub

Private Sub dbgrid3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ekrkjrjk
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
If KeyCode = 13 Then
   With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           nvlinf = 0
           While Not .EOF
                    nvlinf = nvlinf + !VALOR
                    .MoveNext
           Wend
           vlinformado = nvlinf
           vlAreceber = CCur(totalmov) - nvlinf
        End If
   End With
End If
Exit Sub
ekrkjrjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErroGrid4_Keyup
            If KeyCode = vbKeyF10 Then
               dbcombo1.SetFocus
               dbcombo1.SelLength = Len(dbcombo1)
               Exit Sub
            End If

            If KeyCode > 40 Then
               
               dbcombo1 = dbcombo1 & IIf(KeyCode = 190, ".", Chr(KeyCode))
               SendKeys "{end}"
               dbcombo1.SetFocus
               With data4.Recordset
                   .Find ("nome LIKE '" & dbcombo1 & "*'")
                   If .EOF Then
                      MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   End If
               End With
            End If
            If KeyCode = 8 Then
               dbcombo1.SetFocus
               SendKeys "{backspace}"
            End If
            
            If KeyCode = 13 Then
               If Not IsNull(data4.Recordset!nome) Then
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)

                     Txtfields(2) = 0
                     dbcombo1 = "** Consumidor **"
                     datPrimaryRs.Recordset.Update
                     dbgrid4.Visible = False
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     If Day(Date) = Day(data4.Recordset!NASC) And Month(Date) = Month(data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        Beep
                        Beep
                        Beep
                     End If
                     dbcombo1 = data4.Recordset!nome
                     Txtfields(2) = data4.Recordset!Codigo
                     'MsgBox "TESTE"
                     dbgrid4.Visible = False
                     dbgrid1.SetFocus
                     SendKeys "{HOME}"
                     SendKeys "{right}" + "{left}"

                  End If
                  VerDuplicatas
               End If
            End If
            If KeyCode = 27 Then
                dbgrid4.Visible = False
                dbcombo1.SetFocus
            End If
            Exit Sub
            
ErroGrid4_Keyup:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub VerDuplicatas()

End Sub
Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
   
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 If KeyCode = vbKeyRight Then
    
    If DBGRID5.Col = 2 And tabeladegrades.Recordset.AbsolutePosition > 0 Then
        
       gradedeprodutos.SetFocus
    End If
End If
 If KeyCode = 13 And saidagrade = 0 Then
    Text1_KeyPress (13)
    Exit Sub
 Else
    saidagrade = 0
 End If
            
 If KeyCode = 27 And saidagrade = 0 Then
     
     
     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
     dbgrid1.SetFocus
     Exit Sub
 Else
     saidagrade = 0
 End If
 
End Sub

Private Sub DescNota_GotFocus()
  If Len(Txtfields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
               Else
                 DescNota.SelLength = Len(DescNota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               Txtfields(3).SetFocus
            End If
End Sub

Private Sub DescNota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Orçamento" Then
                  If dbcombo1 = "** Consumidor **" Then
                      cmdUpdate.SetFocus
                  Else
                      dbgrid3.SetFocus
                  End If
               Else
                 cmdUpdate.SetFocus
                  
               End If
            End If
End Sub

Private Sub DescNota_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub DescNota_LostFocus()
On Error GoTo FimDesconto
            If data1.Recordset.RecordCount > 0 Then
            If Len(totalbruto) = 0 Then
               totalbruto = 0
            Else
               totalbruto = CCur(totalbruto)
            End If
            If Len(DescNota) > 0 And Len(totalbruto) > 0 Then
               nPercDesconto = (100 * CCur(DescNota)) / totalbruto
            Else
               Exit Sub
            End If
            
            
            cPermiteDesconto = "S"
            'If nPercDesconto > 10 Then
            '   senhadesconto.Show 1
            'End If
            'If cPermiteDesconto = "N" Then
            '   DescNota = 0
            '   Exit Sub
            'End If
            If cPermiteDesconto = "S" Then
               totalmov = totalbruto - DescNota
               
               With data7.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               With data5.Recordset
                    
                    
                    
                    
                      If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               
            End If
            End If
            
            Exit Sub
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "Orcamento"
   DescNota = 0
   DescNota.SetFocus
   DescNota.SelLength = Len(DescNota)
Else
   MsgBox Err.Description & " - " & Err.Number
End If
Resume Next
End Sub

Private Sub estorno_Click()
On Error GoTo eorirk
       nRet = InputBox("Digite o numero do Documento para Estornar", "Estorno de Documento")

        If Len(nRet) > 0 Then
           data1.RecordSource = "select * from Itensorc where docgerado=" & Val(nRet) & "  ORDER BY IDUNICO"
           data1.Refresh

              
           If data1.Recordset.RecordCount > 0 Then
              Dim Tira_U As Variant
              Dim i As String

              nRet = CStr(Val(nRet))
              docgerado = nRet
              dadosunificacao.RecordSource = "select * from dadosunificacao where docgerado=" & Val(nRet)
              dadosunificacao.Refresh
              
              cfazatualizacao = "N"
              
              datPrimaryRs.RecordSource = "select * from dadosorc where CODIGO=" & dadosunificacao.Recordset!notaprincipal & " and recebido ='S'"
              datPrimaryRs.Refresh
              
              
              data7.RecordSource = "select * from parcorc where codigo=" & dadosunificacao.Recordset!notaprincipal & "  ORDER BY IDUNICO"
              data7.Refresh
              
              data5.RecordSource = "select * from pagtoorc where codigo=" & dadosunificacao.Recordset!notaprincipal & " and valor > 0 ORDER BY IDUNICO"
              data5.Refresh
           
           
             If MsgBox("Confirma a estorno do Documento Nº " & nRet & " ?", vbYesNo + vbInformation, "Estorno") = vbNo Then
                datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
                datPrimaryRs.Refresh
                Exit Sub
             End If
             DadosMov.Refresh
             ItensMoviEstoque.Refresh
             With DadosMov.Recordset
                   .AddNew
                   !codmov = "11"
                   !nomemov = "Entrada por Estorno"
                   !tipomov = "E"
                   !Data = Date
                   !feito = "S"
                   !codigovenda = datPrimaryRs.Recordset!CodigoOrcamento
                   .Update
                   nCodigoMovEstoque = !Codigo
             End With
             With data1.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                   While Not .EOF
                              nQuantMov = !quantidade
                              nCodprodMov = !CodProd
                              nCodprod = !CodProd
                              cDescricao = !descricao
                              nQuant = !quantidade
                              nPreco = !Preco
                              nTotal = !Total
                              cCodCor = !codcor
                              CCodTam = !codtam
                              cNomeCor = !nomecor
                              cUnidade = !unidade
                              tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodprodMov
                              tabeladegrades.Refresh
                              With tabeladegrades.Recordset
                                   If .RecordCount > 0 Then
                                      .MoveFirst
                                      If IsNull(!estoqueinicial) = True Then
                                        !estoqueinicial = nQuantMov
                                      Else
                                         !estoqueinicial = !estoqueinicial + nQuantMov
                                     End If
                                      .Update
                                      With ItensMoviEstoque.Recordset
                                          .AddNew
                                          !Codigo = nCodigoMovEstoque
                                          !CodProd = nCodprod
                                          !descricao = cDescricao
                                          !codmov = "11"
                                          !nomemov = "Entrada por Estorno"
                                          !tipomov = "E"
                                          !Data = Date
                                          !quantidade = nQuant
                                          !Preco = nPreco
                                          !Total = nTotal
                                          .Update
                                      End With
                                End If
                             End With
                            .MoveNext
                    Wend
                End If
           End With
           DATA8.RecordSource = "select titulo,LOJA from areceber where titulo='" & docgerado & "U' and loja=" & Form1.lojaAtual.Recordset!Codigo
           DATA8.Refresh
           With DATA8.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           
           data6.RecordSource = "select codigoorc,LOJA from CAIXA where codigoorc='" & docgerado & "U' and loja=" & Form1.lojaAtual.Recordset!Codigo
           data6.Refresh
           With data6.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           
           cheques.RecordSource = "select numero,LOJA from cheques where numero='" & docgerado & "U' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           cheques.Refresh
           With cheques.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
          
           DadosCartao.RecordSource = "select DOC,LOJA FROM VENDASCARTAO WHERE DOC=" & Val(docgerado) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           DadosCartao.Refresh
           With DadosCartao.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           
           notaunificadas.RecordSource = "SELECT * FROM NOTASUNIFICADAS WHERE DOCGERADO=" & Val(nRet)
           notaunificadas.Refresh
           With notaunificadas.Recordset
                If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                         cfazatualizacao = "N"
                         datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & !nota
                         datPrimaryRs.Refresh
                         If datPrimaryRs.Recordset.RecordCount > 0 Then
                            datPrimaryRs.Recordset.Delete
                         End If
                         .Delete
                         .MoveNext
                   Wend
                End If
           End With
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation
        End If
End If
datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
datPrimaryRs.Refresh
cmdAdd_Click

Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo ErroBloqueio
If vInicioVenda = False Then
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

cfazatualizacao = "S"
If naofaz = "S" Then
   naofaz = ""
   Exit Sub
End If

'**** CODIGO QUE ARMAZENA NA VARIÁVEL 'vCodigoControleCX' O CONTROLE PARA OS LANÇAMENTOS NA TABELA CAIXA
abrir.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND codigo = " & Form1.CODCAIXA & " and loja=" & Form1.lojaAtual.Recordset!Codigo
abrir.Refresh
If abrir.Recordset.RecordCount = 0 Then
    MsgBox "O caixa <<" & abrir.Recordset!nome & ">> não esta aberto", vbCritical
    Unload Me
    Exit Sub
Else
    vCodigoControleCX = abrir.Recordset!controlecx
End If

tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!Codigo
tabeladepreco.Refresh

If tabeladepreco.Recordset.RecordCount = 0 Then
   MsgBox "Não existe tabela de Preço.", vbCritical
   Unload Me
   Exit Sub
Else
    
   tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
   TABELAATIVA = tabeladepreco.Recordset!chaveunica
   
End If

dadosunificacao.Refresh
With dadosunificacao.Recordset
    .AddNew
    !feito = "N"
    .Update
    docgerado = !docgerado
End With
  
  With datPrimaryRs.Recordset
                 datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
                 datPrimaryRs.Refresh
                 .AddNew
                 !feito = "N"
                 !Data = Date
                 !Hora = Str(Time)
                 !codmov = "2"
                 !LOJA = Form1.lojaAtual.Recordset!Codigo
                 !nomemov = "Saída por Venda"
                 !tipomov = "S"
                 !codcliente = 0
                 !cliente = "** Consumidor **"
                 .Update
                 Txtfields(5) = !Codigo
                 .Requery
                 Cotacao.SetFocus
            End With
            datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Txtfields(5))
            datPrimaryRs.Refresh
            
            data7.RecordSource = "select * from parcorc where codigo=" & Val(Txtfields(5)) & "  ORDER BY IDUNICO"
            data7.Refresh
     
            data1.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
            data1.Refresh
               
                 With data1.Recordset
                    If .AbsolutePosition + 1 > 0 Then
                       .MoveFirst
                       totalmov = 0
                       While Not .EOF
                                 totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                                 !docgerado = docgerado
                                 .Update
                                 .MoveNext
                       Wend
                   
                   If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                      If Len(Trim(DescNota)) = 0 Then
                         DescNota = 0
                      End If
              
                      totalmov = totalmov - DescNota
                   End If
                   End If
               End With
               
    data5.RecordSource = "select * from pagtoorc where codigo=" & Val(Txtfields(5)) & "  ORDER BY IDUNICO"
    data5.Refresh
    data11.RecordSource = "SELECT * FROM TIPOSDEPAGAMENTOS WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
    data11.Refresh
    data3.RecordSource = "SELECT * FROM VENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
    data3.Refresh
End If
Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErroBloqueio
vInicioVenda = True
With dadosunificacao.Recordset
    .AddNew
    !feito = "N"
    .Update
    docgerado = !docgerado
End With
With datPrimaryRs.Recordset
                 datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
                 datPrimaryRs.Refresh
                 .AddNew
                 !feito = "N"
                 !Data = Date
                 !Hora = Str(Time)
                 !codmov = "2"
                 !LOJA = Form1.lojaAtual.Recordset!Codigo
                 !nomemov = "Saída por Venda"
                 !tipomov = "S"
                 !codcliente = 0
                 !cliente = "** Consumidor **"
                 .Update
                 nCodigoNovo = !Codigo
                 .Requery
                 Cotacao.SetFocus
            End With
        datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(nCodigoNovo)
        datPrimaryRs.Refresh
           
        data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & " ORDER BY IDUNICO"
        data1.Refresh
        
        totalmov = 0
vInicioVenda = True
Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
 On Error GoTo DeleteErr
vInicioVenda = False
With datPrimaryRs.Recordset
        
 If .RecordCount > 0 And .AbsolutePosition > 0 Then

 nRet = MsgBox("Deseja  excluir " & tipodocumento & " ?", vbYesNo)
 If nRet = 6 Then
    cRet = InputBox("Digite o motivo do Cancelamento da Cotação", "Cancelamento de Cotação")
    If Len(cRet) > 0 Then
       CANCELAMENTO.Refresh
       With CANCELAMENTO.Recordset
            .AddNew
            !codigocotacao = datPrimaryRs.Recordset!CodigoOrcamento
            !vendedor = datPrimaryRs.Recordset!vendedor
            !motivo = cRet
            !Data = Date
            !Hora = Time
            .Update
       End With
    End If
   datPrimaryRs.Refresh
    .Delete
  datPrimaryRs.Refresh
 cmdAdd_Click
 End If
  
 End If

  End With
Exit Sub
DeleteErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FechaVenda()
On Error GoTo UpdateErr:

   If data5.Recordset.RecordCount = 0 Then
      MsgBox "É necessário informar uma forma de pagamento", vbYesNo, "Venda"
      Exit Sub
   End If
   ctiponota = "O"
   datPrimaryRs.Recordset!feito = "S"
   datPrimaryRs.Recordset!recebido = "S"
   datPrimaryRs.Recordset!CODCAIXA = Form1.CodOperadorCaixa
   datPrimaryRs.Recordset!objetoCAIXA = Form1.CODCAIXA
   datPrimaryRs.Recordset!totalbruto = totalmov
   datPrimaryRs.Recordset.Update
   cNomeCli = dbcombo1

   If data5.Recordset.RecordCount = 0 Then
     With data5.Recordset
          .AddNew
          !Codigo = Txtfields(0)
          !codforma = "1"
          !GRUPOFORMA = "Avista"
          !forma = "1.1"
          !datafat = Date
          !VALOR = totalmov
          !dias = 0
          data5.Recordset.Update
          dbgrid3.SetFocus
     End With
   End If
   
  With data1.Recordset
       If .AbsolutePosition + 1 > 0 Then
          data1.Recordset.Update
       End If
  End With
  With Form1.lojaAtual.Recordset
        nJuros = IIf(IsNull(!juros), 0, !juros)
        nIncidencia = IIf(IsNull(!incidencia), 0, !incidencia)
        nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
  End With
 
  With datPrimaryRs.Recordset
       data5.Recordset.MoveFirst
       While Not data5.Recordset.EOF
                If data5.Recordset!Destino = "A Receber & Crediario" Then
                   DATA8.Refresh
                   data7.Recordset.MoveFirst
                   While Not data7.Recordset.EOF
                         If data7.Recordset!controle = data5.Recordset!controle Then
                            DATA8.Recordset.AddNew
                            DATA8.Recordset!TITULO = docgerado & "U"
                            DATA8.Recordset!digito = data7.Recordset!parcela
                            If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
                                DATA8.Recordset!codcliente = Txtfields(2)
                                DATA8.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                                DATA8.Recordset!nome = dbcombo1
                            Else
                                DATA8.Recordset!codcliente = !codcliente
                                DATA8.Recordset!LOJA = !LOJA
                                DATA8.Recordset!nome = !cliente
                            End If
                            DATA8.Recordset!codforma = data5.Recordset!codforma
                            DATA8.Recordset!forma = data5.Recordset!forma
                            DATA8.Recordset!VALOR = data7.Recordset!VALOR
                            DATA8.Recordset!valorrestante = data7.Recordset!VALOR
                            DATA8.Recordset!emissao = Date
                            DATA8.Recordset!vencimento = data7.Recordset!Data
                            DATA8.Recordset!dataresto = data7.Recordset!Data
                            DATA8.Recordset!tipojuros = nTipo
                            DATA8.Recordset!incidencia = nIncidencia
                            DATA8.Recordset!juros = nJuros
                            DATA8.Recordset!Situacao = "N"
                            DATA8.Recordset.Update
                            baixarec.Refresh
                            baixarec.Recordset.AddNew
                            baixarec.Recordset!Codigo = DATA8.Recordset!Codigo
                            baixarec.Recordset.Update
                               data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Doc Nº " & docgerado & "U"
                                    !TIPO = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !inicio = "P"
                                    !Data = Date
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !CODCAIXA = Form1.CodOperadorCaixa
                                    !objetoCAIXA = Form1.CODCAIXA
                                    !VALOR = data5.Recordset!VALOR
                                    !CODIGOORC = docgerado & "U"
                                    !controlecx = vCodigoControleCX
                                    .Update
                                End With
                            
                          End If
                          data7.Recordset.MoveNext
                    Wend
                    ImprimeCarne

                ElseIf data5.Recordset!Destino = "Cartao de Credito" Then
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Doc Nº " & docgerado & "U"
                                    !TIPO = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !inicio = "P"
                                    !Data = Date
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !CODCAIXA = Form1.CodOperadorCaixa
                                    !objetoCAIXA = Form1.CODCAIXA
                                    !VALOR = data5.Recordset!VALOR
                                    !CODIGOORC = docgerado & "U"
                                    !controlecx = vCodigoControleCX
                                    .Update
                                End With
                       GeraCartao
                ElseIf data5.Recordset!Destino = "Cheques Recebidos" Then
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Doc Nº " & datPrimaryRs.Recordset!CodigoOrcamento
                                    !TIPO = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !Data = Date
                                    !inicio = "P"
                                    !VALOR = data5.Recordset!VALOR
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !CODIGOORC = docgerado & "U"
                                    !objetoCAIXA = Form1.CODCAIXA
                                    !CODCAIXA = Form1.CodOperadorCaixa
                                    !controlecx = vCodigoControleCX
                                    .Update
                                End With
                               cheques.Refresh
                               historico.Refresh
                               With cheques.Recordset
                                    ChequesOrc4.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & docgerado & "' and controle ='" & data5.Recordset!controle & "'"
                                    ChequesOrc4.datPrimaryRs.Refresh
                                    data7.Recordset.MoveFirst
                                    While Not data7.Recordset.EOF
                                         If data7.Recordset!controle = data5.Recordset!controle Then
                                            .AddNew
                                            !numero = docgerado & "U"
                                            !orc = ChequesOrc4.datPrimaryRs.Recordset!orc
                                            !LOJA = Form1.lojaAtual.Recordset!Codigo
                                            !parcela = ChequesOrc4.datPrimaryRs.Recordset!parcela
                                            !depositar = data7.Recordset!Data
                                            !emissao = Date
                                            !VALOR = data7.Recordset!VALOR
                                            !Banco = ChequesOrc4.datPrimaryRs.Recordset!Banco
                                            !conta = ChequesOrc4.datPrimaryRs.Recordset!conta
                                            !agencia1 = ChequesOrc4.datPrimaryRs.Recordset!agencia1
                                            !numerocheque = ChequesOrc4.datPrimaryRs.Recordset!numerocheque
                                            !CODSITUACAO = "0"
                                            !Situacao = "A DEPOSITAR"
                                            !DATAMOV = data7.Recordset!Data
                                            If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
                                                !codcliente = Txtfields(2)
                                                !cpfcliente = ChequesOrc4.datPrimaryRs.Recordset!cpfcliente
                                                !NomeCliente = dbcombo1
                                            Else
                                                !codcliente = datPrimaryRs.Recordset!codcliente
                                                !NomeCliente = datPrimaryRs.Recordset!cliente
                                            End If
                                            cheques.Recordset.Update
                                            nChaveCheque = !chaveid
                                            With historico.Recordset
                                                .AddNew
                                                !Num = nChaveCheque
                                                !codsituacao1 = "0"
                                                !nomesituacao = "A Depositar"
                                                !Data = data7.Recordset!Data
                                                !VALOR = ChequesOrc4.datPrimaryRs.Recordset!VALOR
                                                .Update
                                            End With
                                            ChequesOrc4.datPrimaryRs.Recordset.MoveNext
                                        End If
                                        data7.Recordset.MoveNext
                                   Wend
                                End With
                                
                ElseIf data5.Recordset!Destino = "Caixa" Then
                       data7.Recordset.MoveFirst
                       While Not data7.Recordset.EOF
                             If data7.Recordset!Data = Date And data7.Recordset!controle = data5.Recordset!controle Then
                                nValor = data7.Recordset!VALOR
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Orçamento Nº " & docgerado & "U"
                                    !TIPO = "Entrada"
                                    !inicio = "P"
                                    !conta = data5.Recordset!forma
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !Data = data7.Recordset!Data
                                    !VALOR = nValor
                                    !CODCAIXA = Form1.CodOperadorCaixa
                                    !objetoCAIXA = Form1.CODCAIXA
                                    !CODIGOORC = docgerado & "U"
                                    !controlecx = vCodigoControleCX
                                    .Update
                                End With
                             End If
                             data7.Recordset.MoveNext
                        Wend
                              
                End If
           
           If Not data5.Recordset.EOF Then
             data5.Recordset.MoveNext
           End If
       Wend
          nRet = AtualizaEstoque()
  End With

dbcombo1 = cNomeCli
datPrimaryRs.Recordset.Update
Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub
Sub GeraCartao()
On Error GoTo dfkndfkj
Cartoes.Refresh
With Cartoes.Recordset
              DadosCartao.RecordSource = "select max(codigovenda) as expr1 from vendascartao"
              DadosCartao.Refresh
              DadosCartao.Recordset.MoveFirst
              If IsNull(DadosCartao.Recordset!EXPR1) Then
                 nCodigoVenda = 1
              Else
                 nCodigoVenda = DadosCartao.Recordset!EXPR1 + 1
              End If
              DadosCartao.RecordSource = "select * from vendascartao where codigovenda=null"
              DadosCartao.Refresh
              If .RecordCount > 0 Then
                 .MoveFirst
                 .Find ("codigocartao=" & data5.Recordset!Cartao)
                 
                 
                 If .EOF Then
                    Exit Sub
                 Else
                    If data5.Recordset!avista = "S" Then
                       nPerc = !PercAvista
                    Else
                       nPerc = !PercAprazo
                    End If
                    
                    perc = nPerc
                    interv = !intervalo
                    nTotalParcelas = 0
                    With data7.Recordset
                         If .RecordCount > 0 Then
                            .MoveFirst
                            While Not .EOF
                                  If !Destino = "Cartao de Credito" And !controle = data5.Recordset!controle Then
                                     nTotalParcelas = nTotalParcelas + 1
                                  End If
                                  .MoveNext
                            Wend
                         End If
                    End With
                    
                    With DadosCartao.Recordset
                         .AddNew
                         !codigovenda = nCodigoVenda
                         !doc = docgerado
                         !emissao = Date
                         !nomecartao = Cartoes.Recordset!nome
                         !codigocartao = data5.Recordset!Cartao
                         !NumerodeParcelas = nTotalParcelas
                         !valornominal = data5.Recordset!VALOR
                         !avista = IIf(data5.Recordset!avista = "S", True, False)
                         !intervalo = interv
                         !percentual = nPerc
                         !NomeCliente = dbcombo1
                         !LOJA = Form1.lojaAtual.Recordset!Codigo
                         .Update
                         nCodId = !IDUNICO
                    End With
                    
                    If data5.Recordset!avista = "S" Then
                       nPerc = !PercAvista
                    Else
                       nPerc = !PercAprazo
                    End If
                    
                    perc = nPerc
                    interv = !intervalo
                    nTotPar = nTotalParcelas
                    nParcela = 1
                    nParcelaNominal = CCur(data5.Recordset!VALOR) / nTotPar
                    dDataBase = Date
                    nDiasInt = Cartoes.Recordset!intervalo
                    
                    data7.Recordset.MoveFirst
                    dtParcelas.Refresh
                    
                    While Not data7.Recordset.EOF
                          If data7.Recordset!controle = data5.Recordset!controle Then
                          With dtParcelas.Recordset
                                .AddNew
                                !codigovenda = nCodigoVenda
                                !parcela = nParcela
                                dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                                DiaUtil = "N"
                                ESabado = "N"
                                EDomingo = "N"
                                EFeriado = "N"
                                While DiaUtil = "N"

                                           feriados.RecordSource = "select * from feriado where diaferiado='" & Format(dDiaVencimento, "m/d/yy") & "'"
                                           feriados.Refresh
                                           With feriados.Recordset
                                           If .RecordCount > 0 Then
                                              .MoveFirst
                                           End If
                                                                                      
                                         
                                           
                                           
                                           If .RecordCount > 0 Then
                                              EFeriado = "S"
                                              dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                           Else
                                              EFeriado = "N"
                                           End If
                                           
                                       End With
                                       If Weekday(dDiaVencimento) = 7 Then
                                          dDiaVencimento = DateAdd("d", 2, dDiaVencimento)
                                          ESabado = "S"
                                       Else
                                          ESabado = "N"
                                       End If
                                       If Weekday(dDiaVencimento) = 1 Then
                                          dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                          EDomingo = "S"
                                       Else
                                          EDomingo = "N"
                                       End If
                                       If EFeriado = "N" And ESabado = "N" And EDomingo = "N" Then
                                           DiaUtil = "S"
                                        
                                       End If
                                       ESabado = "N"
                                       EDomingo = "N"
                                       EFeriado = "N"
                                Wend
                                
                                
                                !vencimento = dDiaVencimento
                                !VALOR = nParcelaNominal
                                !credito = nParcelaNominal - nParcelaNominal * Val(nPerc) / 100
                                .Update
                                nDiasInt = nDiasInt + Cartoes.Recordset!intervalo
                                
                          End With
                           
                          nParcela = nParcela + 1
                          End If
                          data7.Recordset.MoveNext
                    Wend
                 End If
              End If
         End With
Exit Sub
dfkndfkj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub GerarNotasSeparadas()
            On Error GoTo djkdfjk
            
            nDescNota = CCur(IIf(Len(Trim(DescNota)) = 0, 0, DescNota))
            nTotalNota = CCur(totalmov) + nDescNota
            nPercDesconto = Round((CCur(nDescNota) * 100) / nTotalNota, 2)
            
            dadosunificacao.Recordset!notaprincipal = datPrimaryRs.Recordset!Codigo
            dadosunificacao.Recordset.Update
            
            notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(docgerado)
            notaunificadas.Refresh
            
            
            With notaunificadas.Recordset
                 If .RecordCount > 0 Then
                    nCodCLienteUnif = Txtfields(2)
                    cNomeCLienteUnif = dbcombo1
                    .MoveFirst
                    While Not .EOF
                                       Dim vCodLojaAtual As Integer
                                       cfazatualizacao = "N"
                                       datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & notaunificadas.Recordset!nota
                                       datPrimaryRs.Refresh
                                       With datPrimaryRs.Recordset
                                            !CODVENDEDOR = notaunificadas.Recordset!vendedor
                                            !feito = "U"
                                            !recebido = "S"
                                            !controlecx = vCodigoControleCX
                                            !VALOR = nTotalVendaNota
                                            !codcliente = nCodCLienteUnif
                                            !cliente = cNomeCLienteUnif
                                            !codigovenda = docgerado
                                            If !LOJA <> Form1.lojaAtual.Recordset!Codigo Then
                                                AdoCaixas.RecordSource = "SELECT OperadorCX as codcaixa,codigo objetocaixa FROM caixas and loja=" & !LOJA
                                                AdoCaixas.Refresh
                                                With AdoCaixas.Recordset
                                                     If .RecordCount >= 0 Then
                                                        .MoveFirst
                                                        datPrimaryRs.Recordset!CODCAIXA = !CODCAIXA
                                                        datPrimaryRs.Recordset!objetoCAIXA = !objetoCAIXA
                                                     End If
                                                End With
                                            Else
                                               !CODCAIXA = Form1.CodOperadorCaixa
                                               !objetoCAIXA = Form1.CODCAIXA
                                            End If
                                            vCodLojaAtual = !LOJA
                                            .Update
                                            nCodigoNotaUnificada = !Codigo
                                            data1.RecordSource = "select * from itensorc where codigo=" & !Codigo
                                            data1.Refresh
                                            nTotalLiquidoNota = 0
                                            With data1.Recordset
                                                If .RecordCount > 0 Then
                                                   .MoveFirst
                                                   While Not .EOF
                                                             !liquido = !Total - Round((!Total * (nPercDesconto / 100)), 2)
                                                             nTotalLiquidoNota = nTotalLiquidoNota + !Total
                                                             .Update
                                                             .MoveNext
                                                   Wend
                                                End If
                                            End With
                                            
                                            nTotalLiquidoNota = nTotalLiquidoNota - Round((nTotalLiquidoNota * (nPercDesconto / 100)), 2)
                                            nTotalVenda = CCur(totalmov)

                                            With data5.Recordset
                                                 
                                                 If dadospgunif.Recordset Is Nothing Then
                                                    dadospgunif.Refresh
                                                 End If
                                                 .MoveFirst
                                                 nValorDistribuido = 0
                                                 While Not .EOF
                                                            nPercDescontoFormaPG = Round((CCur(IIf(Len(Trim(!VALOR)) = 0, 0, !VALOR)) * 100) / CCur(nTotalVenda), 0)
                                                            nValorFormaNota = Round((nTotalLiquidoNota * (nPercDescontoFormaPG / 100)), 2)
                                                            nValorDistribuido = nValorDistribuido + nValorFormaNota
                                                            With dadospgunif.Recordset
                                                                 .AddNew
                                                                 !Codigo = docgerado
                                                                 !nota = nCodigoNotaUnificada
                                                                 !codforma = data5.Recordset!codforma
                                                                 !forma = data5.Recordset!forma
                                                                 !GRUPOFORMA = data5.Recordset!GRUPOFORMA
                                                                 !VALOR = nValorFormaNota
                                                                 !datafat = data5.Recordset!datafat
                                                                 !Destino = data5.Recordset!Destino
                                                                 !Cartao = data5.Recordset!Cartao
                                                                 !idforma = data5.Recordset!idforma
                                                                 !avista = data5.Recordset!avista
                                                                 !LOJA = vCodLojaAtual
                                                                 .Update
                                                            End With
                                                           .MoveNext
                                                 Wend
                                                 nDiferenca = nTotalLiquidoNota - nValorDistribuido
                                                 'remove este codigo - inicio
                                                 With data5.Recordset
                                                      '.MoveLast
                                                      If nDiferenca > 0 Then
                                                         '!valor = !valor - nDiferenca
                                                         '.Update
                                                      ElseIf nDiferenca < 0 Then
                                                            '!valor = !valor + nDiferenca
                                                            '.Update
                                                      End If
                                                 End With
                                                 'fim do codigo
                                            End With
                                      End With
                            
                              .MoveNext
                    Wend
                 End If
            End With
            
            Exit Sub
djkdfjk:
            MsgBox Err.Description
            Resume Next
End Sub
Function AtualizaEstoque() As Integer

On Error GoTo eorirk
        
        DadosMov.Refresh
        
        ItensMoviEstoque.Refresh
        With DadosMov.Recordset
              
             .AddNew
             !codmov = "2"
             !nomemov = "Saida por Venda"
             !tipomov = "S"
             !Data = Date
             !VALOR = totalmov
             !feito = "S"
             !codigovenda = Val(docgerado)
             .Update
             nCodigoMovEstoque = !Codigo
        End With
        
        With data1.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          Dim cLoja As Integer
          While Not .EOF
                nQuantMov = !quantidade
                nCodprodMov = !CodProd
                nCodprod = !CodProd
                cDescricao = !descricao
                nQuant = !quantidade
                nPreco = !Preco
                nTotal = !Total
                cCodCor = !codcor
                CCodTam = !codtam
                cNomeCor = !nomecor
                cUnidade = !unidade
                If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
                    cLoja = Form1.lojaAtual.Recordset!Codigo
                Else
                    cLoja = !LOJA
                End If
                tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodprodMov
                tabeladegrades.Refresh
                With tabeladegrades.Recordset
                        If .RecordCount > 0 Then
                           .MoveFirst
                           If IsNull(!estoqueinicial) = True Then
                              !estoqueinicial = -nQuantMov
                           Else
                              !estoqueinicial = !estoqueinicial - nQuantMov
                           End If
                          .Update
                          With ItensMoviEstoque.Recordset
                               .AddNew
                               !Codigo = nCodigoMovEstoque
                               !CodProd = nCodprod
                               !descricao = cDescricao
                               !codmov = "2"
                               !nomemov = "Saida por Venda"
                               !tipomov = "S"
                               !Data = Date
                               !quantidade = nQuant
                               !Preco = nPreco
                               !Total = nTotal
                               !codcor = cCodCor
                               !codtam = CCodTam
                               !LOJA = cLoja
                               .Update
                          End With
                        End If
                  End With
                  .MoveNext
            Wend
        End If
   End With
   AtualizaEstoque = 1
   
   Exit Function
   
eorirk:

   MsgBox Err.Description
   Resume Next
End Function


Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:
       
  vInicioVenda = False
  If data1.Recordset.RecordCount = 0 Then
     MsgBox "Orçamento nao pode ser fechado sem itens", vbCritical, "Orçamento"
     Exit Sub
  End If
 
  cNomeCli = dbcombo1
  dadosorc.RecordSource = "SELECT MAX(codigoorcamento)  AS Expr1 From dadosorc"
  dadosorc.Refresh
    If IsNull(dadosorc.Recordset!EXPR1) Then
       nCodigoOrcamento = 1
    Else
       nCodigoOrcamento = dadosorc.Recordset!EXPR1 + 1
    End If
    If Len(Trim(Txtfields(5))) = 0 Then
       Txtfields(5) = nCodigoOrcamento
    End If
 
 If data5.Recordset.RecordCount = 0 Then
    naofaz = "S"
    troconota.dinheiro = totalmov
    troconota.Show 1
    Unload troconota
    With data5.Recordset
              With data11.Recordset
               .MoveFirst
               .Find ("DESCRICAO LIKE 'AVISTA*'")
               nCodigoFormaXX = !chaveunica
              End With
          .AddNew
          
          !Codigo = Txtfields(0)
          !codforma = "1"
          !forma = "1.1"
          !GRUPOFORMA = "Avista"
          !datafat = Date
          !VALOR = totalmov
          !controle = 1
          !dias = 0
          !Destino = "Caixa"
          !idforma = nCodigoFormaXX
          data5.Recordset.Update
          dbgrid3.SetFocus
     End With
     With data7.Recordset
          .AddNew
          !Codigo = Txtfields(0)
          !parcela = 1
          !Data = Date
          !VALOR = totalmov
          !Destino = "Caixa"
          !tipodoc = "Cupom Fiscal"
          !controle = 1
           data7.Recordset.Update
      End With
  Else
     With data5.Recordset
       If .RecordCount > 0 Then
           nInformado = 0
            .MoveFirst
          While Not .EOF
                nInformado = nInformado + !VALOR
                .MoveNext
          Wend
          .MoveFirst
          If nInformado < CCur(totalmov) Then
             MsgBox "O valor informado e MENOR do que o(a) " & UCase(tipodocumento)
             Exit Sub
          End If
       End If
      
     End With
  End If
  
  dbcombo1 = cNomeCli
  datPrimaryRs.Recordset.Update
  
  With data1.Recordset
       .Update
       .Requery
       If .RecordCount > o Then
          .MoveFirst
          While Not .EOF
                If IsNull(!descricao) Then
                   .Delete
                Else
                    If Len(Trim(!descricao)) = 0 Then
                       .Delete
                    End If
                End If
                .MoveNext
          Wend
       End If
  End With
  
  nRet = MsgBox("Deseja Imprimir " & tipodocumento & " ?", vbYesNo, "Orçamento")
  If nRet = 6 Then
      nRet = ImprimeOrcamentoModoTexto(1)
  End If
  
  If tipodocumento <> "Cotação" Then
    FechaVenda
    GerarNotasSeparadas
  End If
  
  If tipodocumento = "Venda" Then
     nRet = MsgBox("Deseja Imprimir CUPOM FISCAL ? ", vbYesNo, "Cupom Fiscal")
     If nRet = 6 Then
        If Form1.lojaAtual.Recordset!impressorafiscal = "Bematech" Then
           nRet = CupomBematech()
        Else
          nRet = CupomCorisco()
        End If
     End If
  End If
  
cmdAdd_Click
Exit Sub
UpdateErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdClose_Click()
Dim cStatus, T As String
If Form1.lojaAtual.Recordset!impressorafiscal = "Corisco" Then
  cStatus = CTV3.FechaComunicacao(T)
End If
'If datPrimaryRs.Recordset!feito = "N" Then
'
'  datPrimaryRs.Recordset!recebido = "N"
'  datPrimaryRs.Recordset!feito = "S"
'  datPrimaryRs.Recordset.Update
'End If
'SendKeys "{right}"
'If MsgBox("Confirma saida do Orçamento ?", vbYesNo, "Orçamento") = vbYes Then
'  If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
'
'  If data5.Recordset.RecordCount = 0 Then
'     MsgBox "Seu ORÇAMENTO será CANCELADO por falta de informação", vbCritical, "Orçamento"
'  With datPrimaryRs.Recordset
 'If data1.Recordset.RecordCount > 0 Then
 '   With data1.Recordset
 '        .MoveFirst
 '        While Not .EOF
 '              .Delete
 '              .MoveNext
 '        Wend
 '   End With
' End If
'    With data5.Recordset
 '        If .RecordCount > 0 Then
'            .MoveFirst
'            While Not .EOF
'                 .Delete
'                 .MoveNext
'            Wend
'         End If
'    End With
'
 '     With data7.Recordset
 '        If .RecordCount > 0 Then
 '           .MoveFirst
 '           While Not .EOF
'                 .Delete
 '                .MoveNext
 '           Wend
 '        End If
 '   End With
    
  '  .Delete
  '  If .AbsolutePosition + 1 > 0 Then
  '  .MovePrevious
  '  End If

  'End With
    
  'End If
  If MsgBox("Deseja Fechar " & tipodocumento & " ?", vbYesNo) = vbYes Then
     Unload Me
  End If

'  End If
'
'End If
End Sub

Private Sub Image1_Click()

End Sub

Private Sub Form_Load()
 GeraPrimeiro = 0
 vInicioVenda = False
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    
    
    'If TECLAENTER = "S" Then
       Text1_KeyPress (13)
       
    'Else
    '    TECLAENTER = "S"
    'End If
    
 End If

End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = 27 Then

     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
     dbgrid1.SetFocus
     Exit Sub
 End If
 
      If KeyCode = vbKeyLeft Then
        If DBGRID5.Visible = True Then
           DBGRID5.SetFocus
           Exit Sub
        End If
      End If
 
End Sub

Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ssj
If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If
If KeyCode = 13 Then
       ntotalavista = 0
                  
                    If data5.Recordset.RecordCount > 0 Then
                        data5.Recordset.MoveFirst
                    While Not data5.Recordset.EOF
                            
                             ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!VALOR), 0, data5.Recordset!VALOR)
                          
                           data5.Recordset.MoveNext
                    Wend
                    End If
            With data5.Recordset
                 .AddNew
                 !Codigo = Val(Txtfields(0))
                 !codforma = data11.Recordset!Codigo
                 !forma = data11.Recordset!GRUPOFORMA
                 !GRUPOFORMA = data11.Recordset!descricao
                 !VALOR = totalmov
                 !datafat = Date
                 !Destino = data11.Recordset!Destino
                 !Cartao = data11.Recordset!Cartao
                 !idforma = data11.Recordset!chaveunica
                 !avista = data11.Recordset!avista
                  data5.Recordset.Update

                 nIdUnicoPgto = !IDUNICO
                 
                 cTipoDoc = data11.Recordset!tipodoc
                 cDestino = data11.Recordset!Destino
                 nCartao = data11.Recordset!Cartao
                 cAvista = data11.Recordset!avista
            End With
            
                     data5.Recordset.Update
                    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
                        data5.Recordset.MoveLast
                    End If
                    
                        data5.Recordset!forma = data11.Recordset!GRUPOFORMA
                        data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
                        data5.Recordset!dias = 0
                        data5.Recordset!datafat = Date
                       cControle = Mid(Time, 7, 2)
                        data5.Recordset!controle = cControle
                        data5.Recordset!VALOR = totalmov - ntotalavista
                        data5.Recordset.Update
                       
                       tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!idforma & "'"
                       tabparcelas.Refresh
                       nValorParcelado = totalmov - ntotalavista
                       If data7.Recordset.RecordCount > 0 Then
                           data7.Recordset.MoveLast
                          nParc = data7.Recordset!parcela + 1
                       Else
                          nParc = 1
                       End If
                       nPrimeiro = 0
                       With tabparcelas.Recordset
                            If .RecordCount > 0 Then
                               .MoveFirst
                                While Not .EOF
                                          nDias = Val(!dias)
                                          nPerc = !percentual
                                          cTipo = "" ' Duplicata normal
                                          
                                          If cDestino = "Cheques Recebidos" Then
                                             data4.RecordSource = "select * from clientes where codigo=" & Val(Txtfields(2))
                                             data4.Refresh
                                             data4.Recordset.MoveFirst
                                             If Not IsNull(data4.Recordset!CPF) Then
                                                cCpf = data4.Recordset!CPF
                                             Else
                                                cCpf = ""
                                             End If
                                              
                                             ChequesOrc4.datPrimaryRs.Recordset.AddNew
                                             ChequesOrc4.datPrimaryRs.Recordset!orc = docgerado
                                             ChequesOrc4.datPrimaryRs.Recordset!parcela = nParc
                                             ChequesOrc4.datPrimaryRs.Recordset!depositar = emissao
                                             ChequesOrc4.datPrimaryRs.Recordset!depositar = DateAdd("d", Val(nDias), MaskEdBox1)
                                             ChequesOrc4.datPrimaryRs.Recordset!VALOR = nValorParcelado * Val(nPerc) / 100
                                             ChequesOrc4.datPrimaryRs.Recordset!NomeCliente = dbcombo1
                                             ChequesOrc4.datPrimaryRs.Recordset!titular = dbcombo1
                                             ChequesOrc4.datPrimaryRs.Recordset!cpftitular = cCpf
                                             ChequesOrc4.datPrimaryRs.Recordset!cpfcliente = cCpf
                                             ChequesOrc4.datPrimaryRs.Recordset!codcliente = Txtfields(2)
                                             ChequesOrc4.datPrimaryRs.Recordset!controle = cControle
                                             ChequesOrc4.datPrimaryRs.Recordset.Update
                                                                                          naofaz = "S"
                                                                                          
                                          End If
 
                                          With data7.Recordset
                                            
                                               .AddNew
 
                                                !Codigo = Val(Txtfields(0))
                                                !parcela = nParc
                                                !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                                                !VALOR = nValorParcelado * Val(nPerc) / 100
                                                !controle = cControle
                                                !TIPO = cTipo
                                                !tipodoc = cTipoDoc
                                                !Destino = cDestino
                                                !Cartao = nCartao
                                                !avista = cAvista
                                                 data7.Recordset.Update
                                          End With
                                         
                                          nParc = nParc + 1
                                         .MoveNext
                     
                                Wend
                                If cDestino = "Cheques Recebidos" Then
                                    ChequesOrc4.Show 1
                                 End If
                    End If
               End With
    grdDataGrid.Visible = False
    codpg.Visible = False


If KeyCode = 13 Then
   With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           nvlinf = 0
           While Not .EOF
                    nvlinf = nvlinf + !VALOR
                    .MoveNext
           Wend
           vlinformado = nvlinf
           vlAreceber = CCur(totalmov) - nvlinf
        End If
        .MoveFirst
        .Find ("idunico=" & nIdUnicoPgto)
   End With
End If

dbgrid3.SetFocus
SendKeys "{right}" + "{right}" + "{right}"

Exit Sub
End If
If KeyCode = 27 Then

grdDataGrid.Visible = False
dbgrid1.SetFocus
codpg.Visible = False
Exit Sub
End If

Exit Sub
ssj:
MsgBox Err.Description

Resume Next
End Sub

Private Sub MaskEdBox1_GotFocus()
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If datPrimaryRs.Recordset!feito = "N" Then
            MaskEdBox1.Mask = "99/99/99"
            Else
              
            End If
            End If
             If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
            End If
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               MaskEdBox2.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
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

 

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            Txtfields(1).SetFocus
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
           
            MonthView1.Visible = False
            MaskEdBox1 = DateClicked
End Sub

Private Sub MonthView1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               MonthView1.Visible = False
            End If
End Sub

Private Sub MonthView1_LostFocus()
            MonthView1.Visible = False
End Sub

Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.SelStart = 0
MaskEdBox3.SelLength = Len(MaskEdBox3)
MaskEdBox3.Mask = "99/99/99"
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
On Error GoTo sksjskd


If KeyAscii = 13 Then
   If data7.Recordset.AbsolutePosition > 0 Then
      data7.Recordset.MoveNext
      MaskEdBox3.SelStart = 0
      MaskEdBox3.SelLength = Len(MaskEdBox3)
      If data7.Recordset.AbsolutePosition < 0 Then
         data7.Recordset.MoveFirst
      End If
   End If
End If

Exit Sub

sksjskd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox3_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub MaskEdBox3_LostFocus()

MaskEdBox3.Mask = ""
End Sub

Private Sub Pagamentos_Click()
    If tipodocumento <> "Cotação" Then
        naofaz = "S"
        PagarDoc.Show 1
        dbgrid1.SetFocus
    End If
    
End Sub

Private Sub Perdescnota_GotFocus()
On Error GoTo dkfjdkfjd
            If Len(Txtfields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
               Else
                 Perdescnota.SelLength = Len(Perdescnota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               Txtfields(3).SetFocus
            End If
Exit Sub
dkfjdkfjd:
MsgBox Err.Description
Resume Next
            
End Sub

Private Sub Perdescnota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               DescNota.SetFocus
               DescNota.SelLength = Len(DescNota)
            End If
            
            
End Sub

Private Sub Perdescnota_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If



End Sub

Private Sub Perdescnota_LostFocus()
On Error GoTo FimDesconto
            If Val(Perdescnota) > 10 Then
                'Rotina de verificacao de permissao
            End If
            If Len(totalbruto) > 0 And Len(Perdescnota) Then
            DescNota = (CCur(totalbruto) * CCur(Perdescnota)) / 100
            'totalmov = totalmov - DescNota
            End If
            Exit Sub
            
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "Orcamento"
   Perdescnota = 0
   Perdescnota.SetFocus
   Perdescnota.SelLength = Len(Perdescnota)
Else
   MsgBox Err.Description
End If
Resume Next
End Sub

 

Private Sub reimprimir_Click()
On Error GoTo eorirk
       nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota/Carne")
       
        If Len(Trim(nRet)) > 0 Then
           nRet = CStr(Val(nRet))
           data1.RecordSource = "select * from Itensorc where docgerado=" & Val(nRet) & "  ORDER BY IDUNICO"
           data1.Refresh
           
           
           If data1.Recordset.RecordCount > 0 Then
              dadosunificacao.RecordSource = "select * from dadosunificacao where docgerado=" & Val(nRet)
              dadosunificacao.Refresh
              docgerado = nRet
              cfazatualizacao = "N"
              
              datPrimaryRs.RecordSource = "select * from dadosorc where CODIGO=" & dadosunificacao.Recordset!notaprincipal & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
              datPrimaryRs.Refresh
              
              
              data7.RecordSource = "select * from parcorc where codigo=" & dadosunificacao.Recordset!notaprincipal & "  ORDER BY IDUNICO"
              data7.Refresh
              
              data5.RecordSource = "select * from pagtoorc where codigo=" & dadosunificacao.Recordset!notaprincipal & " and valor > 0 ORDER BY IDUNICO"
              data5.Refresh
           
           
              If MsgBox("Deseja Imprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão") = vbYes Then
                 ImprimeOrcamentoModoTexto (1)
              End If
              If MsgBox("Deseja Carne Nº " & nRet & " ?", vbYesNo, "Reimpressão") = vbYes Then
                 ImprimeCarne
              End If
              datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
              datPrimaryRs.Refresh
           Else
              MsgBox "Informação digitada não foi encontrada", vbInformation
           End If
        End If
        
        cmdAdd_Click
   
   Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub SoundRec1_GotFocus()

End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)

  On Error GoTo skjsdjksd
  
  
     If KeyAscii = 13 Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
        End If
        dbgrid1.SetFocus
     End If
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
  
Resume Next
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
'On Error GoTo ErroText1Press
If KeyAscii = 13 Then
  If tabeladegrades.Recordset.AbsolutePosition = 0 Or tabeladegrades.Recordset.RecordCount = 0 Then
     Exit Sub
  End If
  'If tabeladegrades.Recordset!estoque <= 0 Then
'     MsgBox "Estoque zerado. Produto não pode ser vendido", vbCritical, "Orçamento"
  '   saidagrade = 1
 '    Exit Sub
 ' End If
  
  With data1.Recordset
                 'If NumRegSele > 0 Then
                 '   .AddNew
                    '' data1.UpdateRecord


                   ' NumRegSele = 1
                 'Else
                 '    NumRegSele = NumRegSele + 1

                 'End If
                 If IsNull(tabeladegrades.Recordset!Venda) Then
                    nPrecoVenda = 0
                 Else
                    nPrecoVenda = tabeladegrades.Recordset!Venda
                 End If
                 .Update
                 !Codigo = Txtfields(0)
                 !CodProd = tabeladegrades.Recordset!chaveunica
                 '!codcor = tabeladegrades.Recordset!codicorprod
                 !nomecor = tabeladegrades.Recordset!COR
                 !codtam = tabeladegrades.Recordset!tamanho
                 !descricao = data10.Recordset!nome '& "  " & tabeladegrades.Recordset!cor & "  " & tabeladegrades.Recordset!tamanho
                  
                 'If EmpresaAtiva.Recordset!tipoali = 1 Then
                 '  !ICMS = data10.Recordset!ICMS
                 'Else
                  '  !ICMS = data10.Recordset!codaliquota
                 'End If
                 !ICMS = data10.Recordset!CodAliquota
                 !quantidade = 1
                 !Preco = nPrecoVenda
                 !Precooriginal = nPrecoVenda
                 !Total = nPrecoVenda
              
                 If Not IsNull(data10.Recordset!unidade) Then
                    !unidade = data10.Recordset!unidade
                 End If
                 cCodMerc = ""
                 If IsNull(tabeladegrades.Recordset!codbarraint) = False Then
                    cCodMerc = tabeladegrades.Recordset!codbarraint
                 End If
                 If IsNull(tabeladegrades.Recordset!Referencia) = False Then
                    cCodMerc = tabeladegrades.Recordset!Referencia
                 End If
                 
                 !ref = cCodMerc
                 If Len(totalmov) = 0 Then
                    totalmov = nPrecoVenda
                 Else
                    totalmov = totalmov + nPrecoVenda
                    totalbruto = totalmov
                 End If
                 data1.Recordset.Update
                         'data4.Refresh
                         'data4.Recordset.MoveFirst
                         'data4.Recordset.FindFirst ("codigo='" & txtFields(2) & "'")
                         
                         'If Not data4.Recordset.NoMatch Then
                         '
                         '   nSalarioAtual = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
                         '
                         '   If totalmov > nSalarioAtual Then
                         '      MsgBox "Ultrapassou o limite de compra"
                         '      data1.Recordset.Delete
                         '      If .AbsolutePosition + 1 > 0 Then
                         '         .Edit
                         '         !Total = !Quantidade * !preco
                         '      End If
                         '      data1.UpdateRecord
                                        
                               tabela.RecordSource = "Select * from itensorc where codigo=" & Val(Txtfields(0))
                               tabela.Refresh
                               totalmov = 0
                               With tabela.Recordset
                                    If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                                       .MoveFirst
                                       While Not .EOF
                                                totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                                                .MoveNext
                                       Wend
                                       totalbruto = totalmov
                                    End If
                         
                                End With
                           ' End If
                          
                         ' End If
                 
                 DBGRID5.Visible = False
                 Text1.Visible = False
                 gradedeprodutos.Visible = False
                 dbgrid1.SetFocus
                 
                 SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                 
                 
                 'With  Data5.Recordset
                 '     If .RecordCount > 0 Then
                 '        .MoveFirst
                 '        While Not .EOF
                 '              .Delete
                 '              .MoveNext
                 '        Wend
                 '     End If
                ' End With
                ' With  Data7.Recordset
                '      If .RecordCount > 0 Then
                 '        .MoveFirst
                  '       While Not .EOF
                  '             .Delete
                  '             .MoveNext
                  '       Wend
                  '    End If
                 'End With
            End With
            End If
            Exit Sub
ErroText1Press:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eororj
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               DBGRID5.SetFocus
               
               
               Exit Sub
End If
 If KeyCode = vbKeyRight Then
               gradedeprodutos.SetFocus
End If
If KeyCode >= 32 Then
               
               If Len(Text1) > 0 Then
                  
                  data10.RecordSource = "select * from cadproduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                  data10.Refresh
                  
               
               End If
                
               
            End If
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
               DBGRID5.SetFocus
               Exit Sub
            End If
If KeyCode = 27 Then
    
     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
     dbgrid1.SetFocus
    Exit Sub
 End If
 Exit Sub
eororj:
 MsgBox Err.Description
 Resume Next
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If



End Sub

Private Sub Timer1_Timer()
  'Gradedeprodutos.Refresh
   
End Sub



Private Sub txtFields_Change(Index As Integer)
        If Index = 0 Then
           If cfazatualizacao = "S" Then
              data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & " order by IDUNICO"
              data1.Refresh
              data7.RecordSource = "select * from parcorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
              data7.Refresh
              data5.RecordSource = "select * from pagtoorc where codigo=" & Val(Txtfields(0)) & " and valor > 0 ORDER BY IDUNICO"
              data5.Refresh
           Else
              cfazatualizacao = "S"
           End If

        End If
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
    
    If Index = 3 Then
        
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(Txtfields(3))) > 0 Then
               'MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
            End If
    End If
    Txtfields(Index).SelStart = 0
    Txtfields(Index).SelLength = Len(Txtfields(Index))
    data4.Refresh
    
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eorkrk
        If KeyAscii = 13 Then
           If Index = 3 Then
              If Len(Trim(Txtfields(3))) = 0 Then
                 Exit Sub
              End If
             If tipodocumento = "Cotação" Then
                If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                SendKeys "{down}" + "{up}"
                dbgrid1.SetFocus
                
             Else
               Txtfields(2).SetFocus
               Txtfields(2).SelStart = 0
               Txtfields(2).SelLength = Len(Txtfields(2))
               
               
             End If
              
           ElseIf Index = 2 Then
                  If Trim(Txtfields(2)) = "0" Then
                     DescD = 0
                     DescC = 0
                     dbcombo1.SetFocus
                     
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     dbgrid1.SetFocus
                  End If
           End If
           
        End If
        Exit Sub
eorkrk:
        MsgBox Err.Description
        Resume Next
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Cotacao.SetFocus
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


            End Sub

 

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo errotxtfls
            If Index = 1 Then
            If Len(Txtfields(1)) > 0 Then
               Data2.Recordset.FindFirst ("sigla='" & Txtfields(1) & "'")
               If Data2.Recordset.NoMatch Then
                    
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
                  Txtfields(1).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codoperador = Data2.Recordset!sigla
                  dbcombo2 = Data2.Recordset!nome
                  'datPrimaryRs.UpdateRecord
               End If
            End If
            End If
            If Index = 3 Then
            If Len(Txtfields(3)) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("codigo='" & Txtfields(3) & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
                  Txtfields(3).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codvendedor = Data3.Recordset!Codigo
                  dbcombo3 = data3.Recordset!nome
                  
                  'datPrimaryRs.UpdateRecord
               End If
            Else
                'txtFields(3).SetFocus
            End If
            End If
            If Index = 2 Then
              If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                
                
                
                 If Len(Txtfields(2)) > 0 And Txtfields(2) <> 0 Then
                 data4.RecordSource = "select * from clientes where codigo=" & Val(Txtfields(2)) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
                 data4.Refresh
                 
                  dbgrid4.Visible = False
               If data4.Recordset.RecordCount = 0 Then
                  MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                  Txtfields(2).SetFocus
               Else
                 
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                     
                     Txtfields(2) = 0
                     dbcombo1 = "** Consumidor **"
                      
                     datPrimaryRs.Recordset.Update
                     Txtfields(2).SetFocus
                     Exit Sub
                  Else
                     If Day(Date) = Day(data4.Recordset!NASC) And Month(Date) = Month(data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        Beep
                        Beep
                        Beep
                     End If
                     dbcombo1 = data4.Recordset!nome
                      
                     
                     datPrimaryRs.Recordset.Update
                  End If
                   VerDuplicatas

                  
               End If
               End If
            End If
            End If
          Exit Sub
errotxtfls:
            MsgBox Err.Description
            Resume Next
End Sub


Function ImprimeOrcamentoModoTexto(nCopias As Variant) As Integer
 On Error GoTo eorjkrj
         
         Dim vPortaImpressora As String
         
         vPortaImpressora = GetImpressoraOrcamento()
         If Len(Trim(vPortaImpressora)) > 0 Then
             Open Trim(vPortaImpressora) For Output As #1
         Else
             Open "DinArquivImpresso.dai" For Output As #1
             ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
         End If
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
         Print #1, cNomeEmpresaAtiva
         
         Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
         Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Print #1, "------------------------------------------------"
         Print #1, "Doc Nº " & docgerado & "U" & "    " & MaskEdBox1 & "   " & MaskEdBox2
         Print #1, Txtfields(2) & " - " & dbcombo1
         If dbcombo1 <> "** Consumidor **" Then
            data4.RecordSource = "select * from clientes where codigo=" & Txtfields(2) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
            data4.Refresh
            data4.Recordset.MoveFirst
            Print #1, "Endereço: " & data4.Recordset!Endereco
            Print #1, "Bairro: " & data4.Recordset!bairro & "    Cidade: " & data4.Recordset!Cidade & "   FONE:" & data4.Recordset!fone1
         End If
         Print #1, "------------------------------------------------"
         Print #1, "------------------------------------------------"
         Print #1, "Ref.  Descrição      Qt.     Preco         Total"
         Print #1, "------------------------------------------------"
         data1.Recordset.MoveFirst
         nTotalItens = 0
         
         While Not data1.Recordset.EOF
            
            cDescricaoItem = data1.Recordset!descricao
            If Not IsNull(data1.Recordset!nome_impresso) Then
               If Len(Trim(data1.Recordset!nome_impresso)) > 0 Then
                  cDescricaoItem = data1.Recordset!nome_impresso
               End If
            End If
            If Not IsNull(data1.Recordset!unidade) Then
             Print #1, Left(cDescricaoItem, 37) & "-" & Left(data1.Recordset!unidade, 2)
            Else
             Print #1, Left(cDescricaoItem, 40)
            End If
            
            strImpresso = ""
            strDetalhes = Padr(IIf(IsNull(data1.Recordset!ref), " ", data1.Recordset!ref), 14, " ")
            strQtd = Padr(IIf(IsNull(data1.Recordset!quantidade), " ", data1.Recordset!quantidade), 3, " ")
            nTotalItens = nTotalItens + data1.Recordset!quantidade
            strValor = Padl(IIf(IsNull(data1.Recordset!Preco), 0, Format(data1.Recordset!Preco, "###,##0.00")), 0)
            strValorTotal = Padl(IIf(IsNull(data1.Recordset!Total), 0, Format(data1.Recordset!Total, "###,##0.00")), 0)
            strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
            strImpresso = strImpresso & strQtd
            strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
            strImpresso = strImpresso & strValor
            strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
            strImpresso = strImpresso & strValorTotal
            Print #1, strImpresso
            data1.Recordset.MoveNext
         
         Wend
         Print #1, "------------------------------------------------"
         Print #1, "             TOTAL BRUTO R$ " & Format(totalbruto, "##,###.00")
         Print #1, "                DESCONTO R$ " & Format(DescNota, "##,###.00")
         Print #1, "              TOTAL LIQ. R$ " & Format(totalmov, "##,###.00")
         Print #1, "             TOTAL DE ITENS " & nTotalItens
         Print #1, "------------------------------------------------"
         
         If tipodocumento = "Orçamento" Then
         Print #1, "Forma de Pagamento"
         Print #1, "------------------------------------------------"
         With data5.Recordset
              .MoveFirst
              While Not data5.Recordset.EOF
                   Print #1, !codforma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!VALOR, "#,###.00")
                   .MoveNext
              Wend
         End With
         Print #1, "------------------------------------------------"
         
         With data7.Recordset
              .MoveLast
              If .RecordCount >= 1 And !Data <> Date Then
                 .MoveFirst
                 Print #1, "Detalhes do Pagamento"
                 Print #1, "------------------------------------------------"
                 
                 While Not .EOF
                       If !Data <> MaskEdBox1 Then
                          Print #1, !parcela & " Venc." & !Data & "  R$ " & Format(!VALOR, "#,###.00")
                       End If
                      .MoveNext
                 Wend
                 Print #1, "DETALHES DAS NOTAS -----------------------------"
                 notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(docgerado)
                 notaunificadas.Refresh
                 With notaunificadas.Recordset
                      If .RecordCount > 0 Then
                         .MoveFirst
                         While Not .EOF
                                data3.RecordSource = "select * from vendedor where codigo='" & !vendedor & "'"
                                data3.Refresh
                                
                                If data3.Recordset.RecordCount > 0 Then
                                   cNomeVendedor = data3.Recordset!nome
                                Else
                                   cNomeVendedor = ""
                                End If
                                Print #1, !nota & "  -  " & cNomeVendedor
                                .MoveNext
                         Wend
                      End If
                 End With
                 Print #1, ""
                 Print #1, ""
                 Print #1, "------------------------------------------------"
                 Print #1, "RECONHECO E PAGAREI A QUANTIA ACIMA"
              End If
         End With
         Print #1, "------------------------------------------------"
         
         If IsNull(datPrimaryRs.Recordset!Entrega) = False Then
            Print #1, "End. de Entrega"
            Print #1, datPrimaryRs.Recordset!Entrega
         End If
         End If
         Print #1, "------------------------------------------------"
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Close #1
         
         If Len(ArvImpresso1) > 0 Then
                 Open ArvImpresso1 For Input As #1
                      ArvImpresso2 = Input(LOF(1), #1)
                 Close
                  
                 If Len(Trim(vPortaImpressora)) = 0 Or (Left(Trim(vPortaImpressora), 3) = "LPT") Then
                    IMPRESSORA.ShowPrinter
                 End If
                    
                 Printer.Print " "
                 Printer.Print " "
                 Printer.Print ArvImpresso2
                 Printer.EndDoc
        End If
         
         
Exit Function
eorjkrj:
MsgBox Err.Description
Resume Next
End Function

Function imprimeBuleto(vencimento As Date, VALOR As Currency, cliente As String)
On Error GoTo errort
            With buletas.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                     .Delete
                     .MoveNext
               Wend
             End If
               .AddNew
               buletas.UpdateRecord
               .MoveLast
               .Edit
               !localpagamento = "QUALQUER BANCO ATE O VENCIMENTO"
               !vencimento = vencimento
               !DATADOC = Date
               !VALOR = VALOR
               !MENSAGEM1 = "APOS O VENCIMENTO COBRAR JUROS DE 0,34% AO DIA"
               !MENSAGEM2 = "+ 2% DE MULTA"
               !SACADO = cliente
               buletas.UpdateRecord
               nRetBul = MsgBox("Confirma a Impressão da Buleta?", vbYesNo, "Impressão de Buletas")
               If nRetBul = 6 Then
                    
                   
                  CrystalReport1.RetrieveDataFiles
                   CrystalReport1.Action = 1
               End If
               
            
            End With
            imprimeBuleto = 0
            
            Exit Function
errort:
            MsgBox Err.Description
            Resume Next
               
End Function

Function CupomCorisco() As Integer

   Dim cStatus As String
   Dim T As String
   Dim cMens As String
   Dim txtCodigo, txtforma, txtMensagem, txtDescricao, txtAliquota, txtqtde, txtvalorunitario As String
   
   
    cStatus = CTV3.AbrirCupom(T)

    'Função que analisa o retorno da impressora
    
    
    
    With data1.Recordset
         .MoveFirst
         While Not .EOF
                   TipoDesconto = "%" 'percentual
                   txtDesconto = "0"
                   txtCodigo = !ref
                   txtDescricao = Left(!descricao, 20)
                   txtAliquota = !ICMS
                   txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
                   If Int(!quantidade) = !quantidade Then
                      TipoQuantidade = "I" 'fracionária
                      txtqtde = Int(!quantidade)
                   Else
                      TipoQuantidade = "F" 'fracionária
                      txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
                   End If
                   cMens = ""
                   cStatus = CTV3.RegistrarItem(txtCodigo, txtDescricao, "T", txtAliquota, txtqtde, txtvalorunitario, cMens)
                   .MoveNext
         Wend
         ' Inicial fechamento
   

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    cMens = ""
    cStatus = CTV3.TotalizarCupom(cMens)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!VALOR) = data5.Recordset!VALOR Then
            
            txtforma = Int(data5.Recordset!VALOR) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!VALOR, "###.00"))
            
         End If
         cMens = ""
         
         cStatus = CTV3.PagarCupom("1", "", "", txtforma, cMens)
         
         
         data5.Recordset.MoveNext
    Wend
    cMens = ""
    txtMensagem = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3
             
    cStatus = CTV3.MensagemPromocional(txtMensagem, "", "", "", "", "", "", "", cMens)
    ' Fecha cupom
    cMens = ""
    cStatus = CTV3.FecharCupom(cMens)
     
    End With
End Function


Function CupomBematech() As Integer
    On Error GoTo dfjdfjk
    Retorno = Bematech_FI_AbreCupom("")

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    With data1.Recordset
    .MoveFirst
     CasasDecimais = 2
    While Not .EOF
      
            TipoQuantidade = "I" 'fracionária
         
         
         'Verifica se o valor unitário é com 2 ou 3 casas decimais
         
         
        
        'Verifica se o desconto é por valor ou por percentual
         TipoDesconto = "%" 'percentual
         txtDesconto = "0"
         txtCodigo = !ref
         txtDescricao = Left(!descricao, 20)
         
         aliquotas.RecordSource = "select * from aliquotas where codigo='" & !ICMS & "'"
         aliquotas.Refresh
         
         If aliquotas.Recordset.RecordCount > 0 Then
            txtAliquota = tiraVirgula(aliquotas.Recordset!ICMS) & "00"
         Else
            txtAliquota = "1700"
         End If
         
         
         
         txtvalorunitario = tiraVirgula(CStr(Format(!Preco - IIf(IsNull(!descv), 0, !descv), "###,###.00")))
         If Int(!quantidade) = !quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
            'MsgBox txtqtde
         End If
         
         
         Retorno = Bematech_FI_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
     
         Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
         
         .MoveNext
                  
         
         
   Wend
   ' Inicial fechamento
    AcrescimoDesconto = "D" 'Desconto

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    
    Retorno = Bematech_FI_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtvalor)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!VALOR) = data5.Recordset!VALOR Then
            
            txtforma = Int(data5.Recordset!VALOR) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!VALOR, "###.00"))
            
         End If
         
         Retorno = Bematech_FI_EfetuaFormaPagamento(data5.Recordset!GRUPOFORMA, txtforma)
         data5.Recordset.MoveNext
    Wend
    
    txtMensagem = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3
             
    
    ' Fecha cupom
     Retorno = Bematech_FI_TerminaFechamentoCupom(txtMensagem)
     
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    End With
    
    
    Exit Function
    
dfjdfjk:
    MsgBox Err.Description
    Resume Next
End Function
Function tiraVirgula(cTexto As String) As String
         cTextoNovo = Trim(cTexto)
         cTextoSemVirgula = ""
         For i = 1 To Len(cTextoNovo)
             cLetra = Mid(cTextoNovo, i, 1)
             If cLetra <> "," And cLetra <> "." Then
                cTextoSemVirgula = cTextoSemVirgula + cLetra
             End If
         Next
         tiraVirgula = cTextoSemVirgula
End Function

Private Sub ImprimeCarne()
On Error GoTo sakjdsa

            cImpressoraAtual = Printer.DriverName
            cPortaAtual = Printer.port
            


            
            IMPRESSORA.ShowPrinter
            
            ret = carne.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
            'carne.PrinterName = Printer.DriverName
            'carne.PrinterPort = Printer.port
            'carne.PrinterDriver = Printer.DriverName
            'Printer.PaperSize = "Personalizado"
            
            
            
            
            carne.SelectionFormula = "{parcorc.codigo}=" & datPrimaryRs.Recordset!Codigo & "  and {parcorc.data} <> #" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# "
            carne.RetrieveDataFiles
            
            carne.Action = 1
            
            
            'Printer.de= cImpressoraAtual
            'Printer.Port = cPortaAtual
            'Printer.PaperSize = "Carta"
            


Exit Sub



sakjdsa:
MsgBox Err.Description
Resume Next

End Sub

