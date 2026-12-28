VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form aPagar 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8595
   ClientLeft      =   1410
   ClientTop       =   45
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "aPagar.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8595
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton btX 
      BackColor       =   &H00E0E0E0&
      Caption         =   "X"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   220
      Left            =   11760
      Style           =   1  'Graphical
      TabIndex        =   97
      Top             =   0
      Width           =   255
   End
   Begin VB.Frame Frame8 
      BackColor       =   &H00D9EEF2&
      Height          =   2220
      Left            =   6690
      TabIndex        =   87
      Top             =   5280
      Width           =   5160
      Begin VB.TextBox Text1 
         BackColor       =   &H00404040&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   345
         Left            =   3000
         TabIndex        =   90
         Top             =   480
         Width           =   1995
      End
      Begin MSMask.MaskEdBox saldorestante 
         DataField       =   "valorrestante"
         DataSource      =   "datPrimaryRS"
         Height          =   345
         Left            =   3000
         TabIndex        =   91
         Top             =   1035
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   609
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;(R$ #,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "dataresto"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   3000
         TabIndex        =   92
         Top             =   1605
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Situação da Duplicata"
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
         Height          =   315
         Left            =   120
         TabIndex        =   95
         Top             =   495
         Width           =   2775
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Saldo Restante"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   120
         TabIndex        =   94
         Top             =   1050
         Width           =   2775
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Data Pgto Restante"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   120
         TabIndex        =   93
         Top             =   1605
         Width           =   2775
      End
      Begin VB.Label Label41 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Detalhes do Pagamento"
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
         Height          =   225
         Left            =   30
         TabIndex        =   89
         Top             =   120
         Width           =   5100
      End
      Begin VB.Label Label40 
         BackColor       =   &H00D9EEF2&
         Height          =   1830
         Left            =   30
         TabIndex        =   88
         Top             =   345
         Width           =   5100
      End
   End
   Begin VB.ListBox OPCAO 
      BackColor       =   &H00000000&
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
      Height          =   540
      ItemData        =   "aPagar.frx":1CFA
      Left            =   10440
      List            =   "aPagar.frx":1D04
      Style           =   1  'Checkbox
      TabIndex        =   19
      Top             =   1180
      Visible         =   0   'False
      Width           =   1130
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "aPagar.frx":1D12
      Height          =   2175
      Left            =   195
      TabIndex        =   5
      Top             =   960
      Width           =   11640
      _ExtentX        =   20532
      _ExtentY        =   3836
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14941951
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "CODIGO"
         Caption         =   "Seq"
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
         DataField       =   "digito"
         Caption         =   "Parc"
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
         DataField       =   "titulo"
         Caption         =   "Doc"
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
      BeginProperty Column04 
         DataField       =   "emissao"
         Caption         =   "Emissão"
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
         DataField       =   "vencimento"
         Caption         =   "Vencimento"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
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
         DataField       =   "mostrar"
         Caption         =   "Pagar(S/N)"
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
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   959,811
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   4289,953
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1184,882
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   0   'False
            Button          =   -1  'True
            ColumnWidth     =   1110,047
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox totalpago 
      Height          =   330
      Left            =   10440
      TabIndex        =   3
      Top             =   1080
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$ #,##0.00;(R$ #,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00D9EEF2&
      Caption         =   "Filtrar Pagamentos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   580
      Left            =   5610
      TabIndex        =   10
      Top             =   380
      Width           =   6240
      Begin VB.CommandButton Command4 
         Height          =   330
         Left            =   5475
         Picture         =   "aPagar.frx":1D2D
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   210
         Width           =   630
      End
      Begin VB.ComboBox situacao 
         Height          =   315
         ItemData        =   "aPagar.frx":3A27
         Left            =   960
         List            =   "aPagar.frx":3A34
         TabIndex        =   12
         Text            =   "TODOS"
         Top             =   225
         Width           =   1875
      End
      Begin MSMask.MaskEdBox dataCF 
         DataSource      =   "datPrimaryRS"
         Height          =   300
         Left            =   4365
         TabIndex        =   14
         Top             =   225
         Width           =   1080
         _ExtentX        =   1905
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox DATACI 
         DataSource      =   "datPrimaryRS"
         Height          =   300
         Left            =   3120
         TabIndex        =   17
         Top             =   225
         Width           =   1080
         _ExtentX        =   1905
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "À"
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
         Height          =   290
         Left            =   4200
         TabIndex        =   15
         Top             =   225
         Width           =   165
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "DE"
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
         Height          =   290
         Left            =   2835
         TabIndex        =   13
         Top             =   225
         Width           =   280
      End
      Begin VB.Label Label7 
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Situação"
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
         Height          =   290
         Left            =   90
         TabIndex        =   11
         Top             =   225
         Width           =   1110
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00D9EEF2&
      Caption         =   "Procurar Documento - < F6 >"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   580
      Left            =   195
      TabIndex        =   0
      Top             =   380
      Width           =   5400
      Begin VB.TextBox Text2 
         Height          =   300
         Left            =   4185
         TabIndex        =   7
         Top             =   225
         Width           =   1170
      End
      Begin VB.TextBox Nome 
         Height          =   300
         Left            =   1200
         TabIndex        =   1
         Top             =   225
         Width           =   2445
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Doc."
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
         Left            =   3660
         TabIndex        =   8
         Top             =   255
         Width           =   420
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor"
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
         Left            =   90
         TabIndex        =   6
         Top             =   255
         Width           =   1095
      End
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   8760
      Top             =   2160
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
      RecordSource    =   "select * from apagar where codigo=null "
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
   Begin Crystal.CrystalReport VisaoDp 
      Left            =   11040
      Top             =   1680
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "C:\saeg\visaodup.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox codclicons 
      Height          =   345
      Left            =   8370
      TabIndex        =   4
      Top             =   2100
      Visible         =   0   'False
      Width           =   645
   End
   Begin VB.TextBox emiteRecibo 
      Height          =   285
      Left            =   6045
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1980
      Visible         =   0   'False
      Width           =   435
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   330
      Left            =   1965
      Top             =   2010
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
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
      RecordSource    =   "select * from fornecedores order by nome"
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
   Begin MSAdodcLib.Adodc data2 
      Height          =   330
      Left            =   1110
      Top             =   1605
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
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
      RecordSource    =   "select * from Banco"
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
   Begin MSAdodcLib.Adodc visaoduplicatas 
      Height          =   330
      Left            =   945
      Top             =   1395
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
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
      RecordSource    =   "select * from visaodupli "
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
   Begin MSAdodcLib.Adodc paramrel 
      Height          =   330
      Left            =   810
      Top             =   1275
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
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
      RecordSource    =   "select * from paramrel"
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
   Begin MSAdodcLib.Adodc Adodc2 
      Height          =   330
      Left            =   570
      Top             =   1185
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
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
      RecordSource    =   "select * from empresas"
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
      Height          =   330
      Left            =   690
      Top             =   1350
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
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
      RecordSource    =   "select * from baixapag where codigo=null"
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
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "emissao"
      DataSource      =   "datPrimaryRS"
      Height          =   375
      Index           =   6
      Left            =   990
      TabIndex        =   9
      Top             =   1530
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc contasapagar 
      Height          =   330
      Left            =   975
      Top             =   1710
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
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
      RecordSource    =   "select * from apagar where codigo=null "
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
   Begin VB.TextBox DTPGLOTE 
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
      Left            =   10080
      TabIndex        =   18
      Top             =   2160
      Visible         =   0   'False
      Width           =   990
   End
   Begin VB.Frame fraDetalhesDoc 
      BackColor       =   &H00D9EEF2&
      Height          =   2175
      Left            =   200
      TabIndex        =   20
      Top             =   3120
      Width           =   11655
      Begin VB.TextBox txtFields 
         DataField       =   "titulo"
         DataSource      =   "datPrimaryRS"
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
         Index           =   0
         Left            =   3420
         TabIndex        =   30
         Top             =   480
         Width           =   1365
      End
      Begin VB.TextBox txtFields 
         DataField       =   "digito"
         DataSource      =   "datPrimaryRS"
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
         Index           =   1
         Left            =   5580
         TabIndex        =   29
         Top             =   480
         Width           =   675
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codcliente"
         DataSource      =   "datPrimaryRS"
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
         Index           =   2
         Left            =   990
         TabIndex        =   28
         Top             =   915
         Width           =   870
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codforma"
         DataSource      =   "datPrimaryRS"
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
         Index           =   4
         Left            =   990
         TabIndex        =   27
         Top             =   1350
         Width           =   870
      End
      Begin VB.TextBox txtFields 
         BackColor       =   &H00FFFFFF&
         DataField       =   "CODIGO"
         DataSource      =   "datPrimaryRS"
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
         Index           =   3
         Left            =   990
         TabIndex        =   24
         Top             =   480
         Width           =   1065
      End
      Begin VB.TextBox txtFields 
         DataField       =   "NOTAFISCAL"
         DataSource      =   "datPrimaryRS"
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
         Index           =   5
         Left            =   7500
         TabIndex        =   23
         Top             =   915
         Width           =   1365
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00404040&
         Caption         =   "Mostrar todos os Registro"
         ForeColor       =   &H00FFFFFF&
         Height          =   230
         Left            =   120
         TabIndex        =   22
         Top             =   160
         Width           =   2145
      End
      Begin MSDataListLib.DataCombo dbcombo1 
         Bindings        =   "aPagar.frx":3A51
         DataField       =   "nome"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   1860
         TabIndex        =   25
         Top             =   915
         Width           =   4425
         _ExtentX        =   7805
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ListField       =   "nome"
         Text            =   "DataCombo1"
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "emissao"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   0
         Left            =   990
         TabIndex        =   26
         Top             =   1785
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "vencimento"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   1
         Left            =   4980
         TabIndex        =   31
         Top             =   1785
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "valor"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   2
         Left            =   7500
         TabIndex        =   32
         Top             =   1785
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;(R$ #,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dbcombo2 
         Bindings        =   "aPagar.frx":3A65
         DataField       =   "forma"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   1860
         TabIndex        =   33
         Top             =   1350
         Width           =   4440
         _ExtentX        =   7832
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         Text            =   "DataCombo1"
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "DATAENTREGA"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   7
         Left            =   10140
         TabIndex        =   34
         Top             =   915
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Documento:"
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
         Index           =   0
         Left            =   2340
         TabIndex        =   44
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Parcela:"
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
         Index           =   1
         Left            =   4860
         TabIndex        =   43
         Top             =   540
         Width           =   720
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Fornec.:"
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
         Index           =   2
         Left            =   120
         TabIndex        =   42
         Top             =   975
         Width           =   720
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Banco"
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
         Index           =   5
         Left            =   120
         TabIndex        =   41
         Top             =   1410
         Width           =   555
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Emissão:"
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
         Index           =   6
         Left            =   120
         TabIndex        =   40
         Top             =   1845
         Width           =   765
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Vencimento:"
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
         Index           =   7
         Left            =   3795
         TabIndex        =   39
         Top             =   1845
         Width           =   1065
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Valor:"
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
         Index           =   10
         Left            =   6900
         TabIndex        =   38
         Top             =   1845
         Width           =   510
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Seq."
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
         Index           =   3
         Left            =   120
         TabIndex        =   37
         Top             =   540
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Data/Entrega"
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
         Index           =   4
         Left            =   8940
         TabIndex        =   36
         Top             =   975
         Width           =   1170
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Nota Fiscal:"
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
         Index           =   9
         Left            =   6420
         TabIndex        =   35
         Top             =   975
         Width           =   1035
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Detalhes do Documento"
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
         Height          =   310
         Left            =   30
         TabIndex        =   21
         Top             =   120
         Width           =   11580
      End
      Begin VB.Label Label11 
         BackColor       =   &H00DBEDF2&
         Height          =   1740
         Left            =   30
         TabIndex        =   57
         Top             =   405
         Width           =   11595
      End
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00D9EEF2&
      Height          =   2220
      Left            =   200
      TabIndex        =   58
      Top             =   5280
      Width           =   6495
      Begin TabDlg.SSTab SSTab1 
         Height          =   1725
         Left            =   120
         TabIndex        =   59
         Top             =   390
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   3043
         _Version        =   393216
         Tab             =   2
         TabHeight       =   520
         BackColor       =   14544110
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Pagto Ate Hoje"
         TabPicture(0)   =   "aPagar.frx":3A79
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame2"
         Tab(0).Control(1)=   "jurosHoje"
         Tab(0).Control(2)=   "valorpgtohoje"
         Tab(0).Control(3)=   "diasatraso"
         Tab(0).Control(4)=   "Label13"
         Tab(0).Control(5)=   "Label14"
         Tab(0).Control(6)=   "Label15"
         Tab(0).ControlCount=   7
         TabCaption(1)   =   "Previsão"
         TabPicture(1)   =   "aPagar.frx":3A95
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "DataPrevista"
         Tab(1).Control(1)=   "diasprev"
         Tab(1).Control(2)=   "jurosprev"
         Tab(1).Control(3)=   "vlrprev"
         Tab(1).Control(4)=   "Label17"
         Tab(1).Control(5)=   "Label18"
         Tab(1).Control(6)=   "Label19"
         Tab(1).Control(7)=   "Label20"
         Tab(1).ControlCount=   8
         TabCaption(2)   =   "Tab.de Juros"
         TabPicture(2)   =   "aPagar.frx":3AB1
         Tab(2).ControlEnabled=   -1  'True
         Tab(2).Control(0)=   "Label2"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).Control(1)=   "Label3"
         Tab(2).Control(1).Enabled=   0   'False
         Tab(2).Control(2)=   "Label4"
         Tab(2).Control(2).Enabled=   0   'False
         Tab(2).Control(3)=   "Label5"
         Tab(2).Control(3).Enabled=   0   'False
         Tab(2).Control(4)=   "lblLabels(8)"
         Tab(2).Control(4).Enabled=   0   'False
         Tab(2).Control(5)=   "MaskEdBox1(4)"
         Tab(2).Control(5).Enabled=   0   'False
         Tab(2).Control(6)=   "MaskEdBox1(5)"
         Tab(2).Control(6).Enabled=   0   'False
         Tab(2).Control(7)=   "MaskEdBox1(3)"
         Tab(2).Control(7).Enabled=   0   'False
         Tab(2).Control(8)=   "Frame5"
         Tab(2).Control(8).Enabled=   0   'False
         Tab(2).Control(9)=   "Frame1"
         Tab(2).Control(9).Enabled=   0   'False
         Tab(2).ControlCount=   10
         Begin VB.Frame Frame1 
            Height          =   30
            Left            =   2880
            TabIndex        =   62
            Top             =   1080
            Width           =   3225
         End
         Begin VB.Frame Frame5 
            Height          =   1290
            Left            =   2880
            TabIndex        =   61
            Top             =   360
            Width           =   45
         End
         Begin VB.Frame Frame2 
            Height          =   1275
            Left            =   -72900
            TabIndex        =   60
            Top             =   360
            Width           =   45
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "juros"
            DataSource      =   "datPrimaryRS"
            Height          =   330
            Index           =   3
            Left            =   1920
            TabIndex        =   63
            Top             =   727
            Width           =   945
            _ExtentX        =   1667
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "#,##0.00;(#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "incidencia"
            DataSource      =   "datPrimaryRS"
            Height          =   330
            Index           =   5
            Left            =   5400
            TabIndex        =   64
            Top             =   1200
            Width           =   405
            _ExtentX        =   714
            _ExtentY        =   582
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "tipojuros"
            DataSource      =   "datPrimaryRS"
            Height          =   330
            Index           =   4
            Left            =   5400
            TabIndex        =   65
            Top             =   585
            Width           =   405
            _ExtentX        =   714
            _ExtentY        =   582
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox jurosHoje 
            Height          =   330
            Left            =   -70155
            TabIndex        =   66
            Top             =   555
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   582
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox valorpgtohoje 
            Height          =   345
            Left            =   -70155
            TabIndex        =   67
            Top             =   1170
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox diasatraso 
            Height          =   330
            Left            =   -74400
            TabIndex        =   68
            Top             =   960
            Width           =   900
            _ExtentX        =   1588
            _ExtentY        =   582
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "0"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DataPrevista 
            Height          =   345
            Left            =   -72960
            TabIndex        =   69
            Top             =   495
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   609
            _Version        =   393216
            MaxLength       =   8
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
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
         Begin MSMask.MaskEdBox diasprev 
            Height          =   345
            Left            =   -74280
            TabIndex        =   70
            Top             =   1155
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "0"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox jurosprev 
            Height          =   345
            Left            =   -72960
            TabIndex        =   71
            Top             =   1155
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox vlrprev 
            Height          =   345
            Left            =   -70440
            TabIndex        =   72
            Top             =   1155
            Width           =   1530
            _ExtentX        =   2699
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Juros de Atraso:"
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
            Height          =   255
            Index           =   8
            Left            =   195
            TabIndex        =   84
            Top             =   765
            Width           =   1725
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<1> - Ao Dia"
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
            Height          =   255
            Left            =   3075
            TabIndex        =   83
            Top             =   1155
            Width           =   2100
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<2>- Ao Mês"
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
            Height          =   255
            Left            =   3075
            TabIndex        =   82
            Top             =   1380
            Width           =   2100
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<2>- Em Percentual"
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
            Height          =   255
            Left            =   3075
            TabIndex        =   81
            Top             =   750
            Width           =   2145
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<1> - Em Valor"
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
            Left            =   3075
            TabIndex        =   80
            Top             =   465
            Width           =   2145
         End
         Begin VB.Label Label13 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Valor C/ Juros"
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
            Height          =   255
            Left            =   -72720
            TabIndex        =   79
            Top             =   1215
            Width           =   2415
         End
         Begin VB.Label Label14 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Juros de Atraso"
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
            Height          =   255
            Left            =   -72720
            TabIndex        =   78
            Top             =   600
            Width           =   2385
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Dias de Atraso"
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
            Height          =   255
            Left            =   -74880
            TabIndex        =   77
            Top             =   600
            Width           =   1815
         End
         Begin VB.Label Label17 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Data Prevista"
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
            Height          =   255
            Left            =   -74880
            TabIndex        =   76
            Top             =   540
            Width           =   1785
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            BackStyle       =   0  'Transparent
            Caption         =   "Dias"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   -74820
            TabIndex        =   75
            Top             =   1200
            Width           =   405
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            BackStyle       =   0  'Transparent
            Caption         =   "Juros"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   -73605
            TabIndex        =   74
            Top             =   1200
            Width           =   510
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Previsto"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   -71820
            TabIndex        =   73
            Top             =   1200
            Width           =   1335
         End
      End
      Begin VB.Label Label28 
         BackColor       =   &H00D9EEF2&
         Height          =   1830
         Left            =   30
         TabIndex        =   86
         Top             =   345
         Width           =   6420
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Em Caso de Atraso"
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
         Height          =   220
         Left            =   30
         TabIndex        =   85
         Top             =   120
         Width           =   6435
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00E3FEFF&
      Height          =   975
      Left            =   200
      TabIndex        =   47
      Top             =   7440
      Width           =   11655
      Begin VB.CommandButton Command1 
         BackColor       =   &H00DCF9FA&
         Caption         =   "&Individual"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   10395
         Style           =   1  'Graphical
         TabIndex        =   56
         Top             =   600
         Width           =   975
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00DCF9FA&
         Caption         =   "&Sintetico"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7575
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   600
         Width           =   975
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         BackColor       =   &H00DCF9FA&
         Caption         =   "A&nalitico"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6600
         Style           =   1  'Graphical
         TabIndex        =   53
         Top             =   600
         Width           =   975
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   4365
         Picture         =   "aPagar.frx":3ACD
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   3030
         Picture         =   "aPagar.frx":46CF
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   1695
         Picture         =   "aPagar.frx":5345
         Style           =   1  'Graphical
         TabIndex        =   49
         Top             =   150
         Width           =   1095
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
         Left            =   360
         Picture         =   "aPagar.frx":5DB9
         Style           =   1  'Graphical
         TabIndex        =   48
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton Command5 
         BackColor       =   &H00DCF9FA&
         Caption         =   "Em &Lote"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9420
         Style           =   1  'Graphical
         TabIndex        =   54
         Top             =   600
         Width           =   975
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   810
         Left            =   8640
         Picture         =   "aPagar.frx":6978
         Stretch         =   -1  'True
         Top             =   150
         Width           =   2800
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   810
         Left            =   5880
         Picture         =   "aPagar.frx":8396
         Top             =   150
         Width           =   2760
      End
      Begin VB.Label Label27 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   40
         TabIndex        =   52
         Top             =   120
         Width           =   11460
      End
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DinnamuS - Contas a Pagar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E3FEFF&
      Height          =   330
      Left            =   120
      TabIndex        =   96
      Top             =   0
      Width           =   3810
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   360
      Left            =   0
      Top             =   0
      Width           =   11895
   End
   Begin VB.Label Label26 
      BackColor       =   &H00000000&
      Height          =   8655
      Left            =   11880
      TabIndex        =   46
      Top             =   0
      Width           =   135
   End
   Begin VB.Label Label25 
      BackColor       =   &H00000000&
      Height          =   8655
      Left            =   0
      TabIndex        =   45
      Top             =   0
      Width           =   135
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   165
      Left            =   120
      Top             =   8430
      Width           =   11895
   End
End
Attribute VB_Name = "aPagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Option Explicit
#If Win32 Then
  Private Declare Function Extenso Lib "Extens32.dll" Alias "extenso" (ByVal valor As String, ByVal retorno As String) As Integer
#Else
  Private Declare Function Extenso Lib "Extens16.dll" Alias "extenso" (ByVal valor As String, ByVal retorno As String) As Integer
#End If


Public NAOSAI As Integer
Public codigocliente As String

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
                If KeyAscii = 13 Then
                   txtFields(4).SetFocus
                End If
End Sub

Private Sub chkFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Private Sub btX_Click()
    cmdClose_Click
End Sub

Private Sub Check1_Click()
            datPrimaryrs.RecordSource = "select * from apagar order by nome"
            datPrimaryrs.Refresh
End Sub

Private Sub cmdAdd_Click()
            
            With datPrimaryrs.Recordset
                 If .RecordCount = 0 Then
                    cCodigo = Year(Date) & "1"
                    
                 Else
                    .MoveLast
                    cCodigo = !titulo + 1
                 End If
                 .AddNew
                 
                 '!titulo = cCodigo
                 !digito = 1
                 !emissao = Date
                 !LOJA = Form1.lojaAtual.Recordset!codigo
                 !dataEntrega = Date
               
                 !juros = 0
                 !tipojuros = 1
                 !incidencia = 1
                 !situacao = "N"
                 
                 'cmdUpdate_Click
                 .Update
                ' MsgBox !Codigo
                 'datPrimaryRs.RecordSource = "select * from areceber"
                 'datPrimaryRs.Refresh
                 txtFields(0).SetFocus
                 'txtFields(2).SetFocus
                 
            End With
            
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
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub cmdClose_Click()
    If NAOSAI = "0" Then
       Unload Me
    Else
       NAOSAI = "0"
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
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo skfdkjd
            With datPrimaryrs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
                    If !situacao = "Q" Or !situacao = "A" Then
                       MsgBox "Titulo quitado ou amortizado apagado. Verifique Baixas", vbCritical, "A Receber"
                       Exit Sub
                    End If
                    nRet = MsgBox("Confirma exclusão do titulo", vbYesNo, "Vendedores")
                    If nRet = 6 Then
                      
                     
                      .Delete
                       
                    End If
                 End If
            End With
            datPrimaryrs.Refresh
            Exit Sub
skfdkjd:
            MsgBox Err.Description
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
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo errorsd
            With datPrimaryrs.Recordset
                 If .AbsolutePosition > 0 Then
                            nTotal = .RecordCount
           nRegistroatual = .AbsolutePosition
           
          
          .Update
          
          
          .Requery
         datPrimaryrs.RecordSource = "select * from apagar where codigo=null"
         datPrimaryrs.Refresh
                     
                    
                 End If
            End With
            Exit Sub
errorsd:
            MsgBox Err.Description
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
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub Command1_Click()
            If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
               ConsAPagar.Show 1
               txtFields_Change (3)
               'cmdUpdate_Click
            End If
End Sub

Private Sub Command2_Click()
      Relatorioapagar.Show 1
End Sub

Private Sub Command3_Click()
       Relatorioapagar2.Show 1
End Sub

Private Sub Command4_Click()
On Error GoTo skjdskj


If situacao = "TODOS" Then
   datPrimaryrs.RecordSource = "SELECT * FROM APAGAR WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
ElseIf situacao = "PAGOS" Then
       datPrimaryrs.RecordSource = "SELECT * FROM APAGAR WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo & "  AND SITUACAO='Q'"
ElseIf situacao = "PENDENTES" Then
       datPrimaryrs.RecordSource = "SELECT * FROM APAGAR WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo & "  AND SITUACAO='N'"
End If

If IsDate(DATACI) And IsDate(dataCF) Then
   If situacao = "PAGOS" Then
     datPrimaryrs.RecordSource = datPrimaryrs.RecordSource & "and codigo in (select distinct codigo from baixapag where datapagamento>='" & Format(DATACI, "MM/DD/YY") & "' and datapagamento<='" & Format(dataCF, "MM/DD/YY") & "')"
   Else
      datPrimaryrs.RecordSource = datPrimaryrs.RecordSource & " AND vencimento >='" & Format(DATACI, "MM/DD/YY") & "' AND vencimento<='" & Format(dataCF, "MM/DD/YY") & "'"
   End If
End If
datPrimaryrs.RecordSource = datPrimaryrs.RecordSource & " order by vencimento"
datPrimaryrs.Refresh

With datPrimaryrs.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  If !situacao <> "Q" Then
                     !mostrar = "SIM"
                  Else
                     !mostrar = "PG"
                  End If
                  .Update
                  .MoveNext
        Wend
     End If
End With
Exit Sub
skjdskj:
MsgBox Err.Description
Resume Next
            
End Sub

 
Private Sub Command6_Click()
On Error GoTo aksjkskjs
        With datPrimaryrs.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               visaoduplicatas.Refresh
               With visaoduplicatas.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               While Not .EOF
                    With visaoduplicatas.Recordset
                         .AddNew
                         
                         
                         !titulo = datPrimaryrs.Recordset!titulo
                         !digito = datPrimaryrs.Recordset!digito
                         !cliente = datPrimaryrs.Recordset!nome
                         !vencimento = datPrimaryrs.Recordset!vencimento
                         !valordup = datPrimaryrs.Recordset!valor
                         !valorrestante = datPrimaryrs.Recordset!valorrestante
                         !valorpago = totalpago
                         !situacao = datPrimaryrs.Recordset!situacao
                         visaoduplicatas.Recordset.Update
                          
                    End With
                    
                    .MoveNext
               Wend
                ret = VisaoDp.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
               VisaoDp.WindowState = crptMaximized
               VisaoDp.RetrieveDataFiles
               VisaoDp.Action = 1
            End If
        End With
        Exit Sub
aksjkskjs:
        MsgBox Err.Description
End Sub

Private Sub dataf_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Private Sub datai_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Private Sub Command7_Click()

End Sub

Private Sub Command5_Click()
On Error GoTo skdjskj


If MsgBox("Confirma o pagamento de TODAS AS DUPLICATAS SELECIONADAS?", vbYesNo + vbInformation, "Baixa Lote") = vbYes Then
   BaixaLote.Show 1
   dDataPagto = DTPGLOTE
 
   If Not IsDate(dDataPagto) Then
      Exit Sub
   End If
   With datPrimaryrs.Recordset
        If .RecordCount > 0 Then
        .MoveFirst
           While Not .EOF
                If !situacao <> "Q" And !mostrar = "SIM" Then
                With ConsAPagar.tabela.Recordset
                      .AddNew
                      ConsAPagar.tabela.Recordset!codigo = Val(aPagar.txtFields(3))
                      ConsAPagar.tabela.Recordset!titulo = aPagar.txtFields(0)
                      ConsAPagar.tabela.Recordset!digito = aPagar.txtFields(1)
                      ConsAPagar.tabela.Recordset!datapagamento = dDataPagto
                      ConsAPagar.tabela.Recordset!valorpago = MaskEdBox1(2)
                      ConsAPagar.tabela.Recordset!valorjuros = 0
                      ConsAPagar.tabela.Recordset!valorcomjuros = 0
                      ConsAPagar.tabela.Recordset!valorsemjuros = 0
                      ConsAPagar.tabela.Recordset!codigocaixa = 0
                      ConsAPagar.tabela.Recordset!tipopag = "DINHEIRO"
                      ConsAPagar.tabela.Recordset.Update
                      
                  End With
                  !situacao = "Q"
                  !valorrestante = 0
                  !dataresto = dDataPagto
                  .Update
                 End If
                  .MoveNext
                  
            Wend
         End If
   End With
   
End If




Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dataCF_GotFocus()
dataCF.SelStart = 0
dataCF.SelLength = Len(DATACI)
End Sub

Private Sub dataCF_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command4.SetFocus
End If


End Sub

Private Sub DATACI_GotFocus()
DATACI.SelStart = 0
DATACI.SelLength = Len(DATACI)
End Sub

Private Sub DATACI_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dataCF.SetFocus
End If
End Sub

Private Sub DataPrevista_GotFocus()
            DataPrevista.SelStart = 0
            DataPrevista.SelLength = 8
End Sub

Private Sub DataPrevista_KeyPress(KeyAscii As Integer)
On Error GoTo errodataprev
        If KeyAscii = 13 Then
           diasprev = calcDias(DataPrevista)
           jurosprev = CalculoJuros(DataPrevista)
           vlrprev = CalculoParaPagamento(DataPrevista)
           DataPrevista.SelStart = 0
           DataPrevista.SelLength = 8
        End If
        Exit Sub
errodataprev:
MsgBox Err.Description
End Sub

Private Sub datPrimaryRs_Reposition()
 On Error GoTo erroactive
             datPrimaryrs.Caption = "Registro " & datPrimaryrs.Recordset.AbsolutePosition + 1
           If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
              
            If IsNull(aPagar.datPrimaryrs.Recordset!valorrestante) Then
               totalapagar = 0
            Else
                    
               totalapagar = aPagar.datPrimaryrs.Recordset!valorrestante
            End If
            cSituacaoTitulo = aPagar.datPrimaryrs.Recordset!situacao
            If cSituacaoTitulo = "Q" Then
               Text1 = "Quitado"
               
            ElseIf cSituacaoTitulo = "A" Then
               Text1 = "AMORTIZADO"
               dataresto = aPagar.datPrimaryrs.Recordset!dataresto
               
            Else
               Text1 = "EM ABERTO"
              
            End If
            
            cliente = aPagar.dbcombo1
            titulo = datPrimaryrs.Recordset!titulo
            digito = datPrimaryrs.Recordset!digito
            tabela.RecordSource = "select * from baixapag where titulo='" & titulo & "' and digito='" & digito & "'"
            tabela.Refresh
            totalpago = 0
            With tabela.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          If Not IsNull(!valorpago) Then
                             totalpago = totalpago + !valorpago
                          End If
                          .MoveNext
                    Wend
                    .MoveFirst
                 End If
                 
            End With
            
             

          
           valorpgtohoje = CalculoParaPagamento(Date)
           jurosHoje = CalculoJuros(Date)
           diasatraso = calcDias(Date)
            
            sstab1.Tab = 0
           'saldorestante = datPrimaryRs.Recordset!Valor - CCur(totalpago)
           End If
           Exit Sub
erroactive:
            MsgBox Err.Description
End Sub
Function calcDias(dDataPgto) As Integer
On Error GoTo calcDias
               If IsNull(datPrimaryrs.Recordset!vencimento) Or IsNull(datPrimaryrs.Recordset!dataresto) Then
                  Exit Function
               End If
               nIncidencia = IIf(IsNull(datPrimaryrs.Recordset!incidencia), 0, datPrimaryrs.Recordset!incidencia)
               If IsNull(datPrimaryrs.Recordset!situacao) Then
                  dVencimento = datPrimaryrs.Recordset!vencimento
               Else
                  dVencimento = datPrimaryrs.Recordset!dataresto
               End If
              
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               ElseIf nIndidencia = 2 Then
                  nDiasAtraso = DateDiff("m", dVencimento, dDataPgto)
               End If

            calcDias = nDiasAtraso
Exit Function

calcDias:
    MsgBox Err.Description
        
End Function
Function CalculoParaPagamento(dDataPgto As Date) As Currency
On Error GoTo errocalculo
               If IsNull(datPrimaryrs.Recordset!vencimento) Or IsNull(datPrimaryrs.Recordset!valorrestante) Then
                  Exit Function
               End If
               nJuros = 0
               nIncidencia = 1
               nTipoJuros = 1
               nValorResto = 0
               nValorDoc = datPrimaryrs.Recordset!valorrestante
               dVencimento = MaskEdBox1(1)
               nValorJurosAtraso = 0
               
               nJuros = IIf(IsNull(datPrimaryrs.Recordset!juros), 0, datPrimaryrs.Recordset!juros)
               nTipoJuros = IIf(IsNull(datPrimaryrs.Recordset!tipojuros), 0, datPrimaryrs.Recordset!tipojuros)
               nIncidencia = IIf(IsNull(datPrimaryrs.Recordset!incidencia), 0, datPrimaryrs.Recordset!incidencia)
               
               If IsNull(datPrimaryrs.Recordset!situacao) Then
                  dVencimento = datPrimaryrs.Recordset!vencimento
               Else
                  dVencimento = datPrimaryrs.Recordset!dataresto
               End If
              
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               ElseIf nIndicendia = 2 Then
                  nDiasAtraso = DateDiff("m", dVencimento, dDataPgto)
               End If
               If nDiasAtraso > 0 Then
                
                  situacaotitulo = "Atraso de " & nDiasAtraso & IIf(nIncidencia = 1, " Dia(s)", " Mês(es)")
                  If nTipoJuros = 1 Then
                     nValorJurosAtraso = nJuros * nDiasAtraso
                  Else
                     nValorJurosAtraso = ((nValorDoc * nJuros) / 100) * nDiasAtraso
                     
                  End If
                  
                  valorcalcjuros = nValorDoc + nValorJurosAtraso
               Else
                  valorcalcjuros = nValorDoc
               End If
               CalculoParaPagamento = valorcalcjuros
               
               Exit Function
               
               
errocalculo:
               MsgBox Err.Description
End Function
Function CalculoJuros(dDataPgto As Date) As Currency
On Error GoTo errocalculo
               nJuros = 0
               nIncidencia = 1
               nTipoJuros = 1
               nValorResto = 0
               nValorDoc = datPrimaryrs.Recordset!valorrestante
               dVencimento = MaskEdBox1(1)
               nValorJurosAtraso = 0
                
               nJuros = IIf(IsNull(datPrimaryrs.Recordset!juros), 0, datPrimaryrs.Recordset!juros)
               nTipoJuros = IIf(IsNull(datPrimaryrs.Recordset!tipojuros), 0, datPrimaryrs.Recordset!tipojuros)
               nIncidencia = IIf(IsNull(datPrimaryrs.Recordset!incidencia), 0, datPrimaryrs.Recordset!incidencia)
               
                 If IsNull(datPrimaryrs.Recordset!situacao) Then
                  dVencimento = datPrimaryrs.Recordset!vencimento
               Else
                  dVencimento = datPrimaryrs.Recordset!dataresto
               End If
                   
               
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               ElseIf nIncidencia = 2 Then
                  nDiasAtraso = DateDiff("m", dVencimento, dDataPgto)
               End If
               
               If nDiasAtraso > 0 Then
                 
                  If nTipoJuros = 1 Then
                     nValorJurosAtraso = nJuros * nDiasAtraso
                  Else
                     nValorJurosAtraso = ((nValorDoc * nJuros) / 100) * nDiasAtraso
                  End If
               Else
                  nValorJurosAtraso = 0
               End If
               CalculoJuros = nValorJurosAtraso
               Exit Function
               
errocalculo:
               MsgBox Err.Description
End Function

Private Sub DataPrevista_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub dbcombo1_GotFocus()
If datPrimaryrs.Recordset.AbsolutePosition <= 0 Then
  cmdAdd.SetFocus
End If
dbcombo1.BackColor = &HC0FFFF      ' Amarelo
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(5).SetFocus
            End If
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo rekrjk
            With data1.Recordset
            If Len(Trim(dbcombo1)) > 0 Then
            .MoveFirst
            .Find ("nome='" & dbcombo1 & "'")
            If .EOF Then
               MsgBox "Fornecedor não cadastrado", vbCritical, "Contas a Pagar"
               dbcombo1.SetFocus
            Else
               txtFields(2) = !codigo
            End If
            End If
            End With
            
            dbcombo1.BackColor = &HFFFFFF    ' branco
            Exit Sub
rekrjk:
            MsgBox Err.Description
End Sub

Private Sub DBCombo2_GotFocus()
If datPrimaryrs.Recordset.AbsolutePosition <= 0 Then
  cmdAdd.SetFocus
End If
dbcombo2.BackColor = &HC0FFFF    ' Amarelo"
 
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               MaskEdBox1(0).SetFocus
            End If
End Sub

Private Sub DBCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub DBCombo2_LostFocus()
            On Error GoTo ejkerkjer
            With data2.Recordset
            If Len(Trim(dbcombo2)) > 0 Then
            .MoveFirst
            .Find ("nome='" & dbcombo2 & "'")
            If .EOF Then
               MsgBox "Banco não cadastrado", vbCritical, "Contas a Receber"
               dbcombo2.SetFocus
            Else
               txtFields(4) = !NumeroBanco
            End If
            End If
            End With
            
dbcombo2.BackColor = &HFFFFFF    ' branco
            Exit Sub
ejkerkjer:
            MsgBox Err.Description
End Sub

Private Sub dbgrid1_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo DKFJKJ
With datPrimaryrs.Recordset
If ColIndex = 7 And .AbsolutePosition > 0 Then
   If Trim(!mostrar) <> "PG" Then
      OPCAO.Selected(0) = False
      OPCAO.Selected(1) = False
      OPCAO.Top = 1180 + (230 * DBGRID1.Row)
      OPCAO.Left = DBGRID1.Columns(7).Left + 100
      OPCAO.Visible = True
      OPCAO.SetFocus
   End If
End If
End With
Exit Sub
DKFJKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo skdjskdjsk
If UCase(Chr(KeyAscii)) Like "[NS]" Then
Exit Sub
'verificar rotina
With datPrimaryrs.Recordset
     If .AbsolutePosition > 0 Then
     
        If Trim(!mostrar) <> "PG" Then
           
           
           
           If UCase(Chr(KeyAscii)) = "N" Then
               DBGRID1.Columns(7).Value = "NÃO"
               MsgBox "Não"
               
              
           ElseIf UCase(Chr(KeyAscii)) = "S" Then
                  DBGRID1.Columns(7).Value = "SIM"
                  MsgBox "SIM"
              
           End If
           
           
           
           
           
           
           
        End If
     End If
End With
        



End If


Exit Sub
skdjskdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
            
End Sub

Private Sub DBGrid2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               dbgrid2.Visible = False
               nome.SetFocus
               KeyAscii = 0
               NAOSAI = "1"
            End If
            If KeyAscii = 13 Then
               nome = data1.Recordset!nome
               codigocliente = data1.Recordset!codigo
               dbgrid2.Visible = False
               datai.SetFocus
            End If
End Sub

Private Sub Emissao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   datai.SetFocus
End If
End Sub


Private Sub datai_GotFocus()
            datai.Mask = "99/99/99"
            datai.SelLength = 8
End Sub
      
            

Private Sub datai_KeyPress(KeyAscii As Integer)
            
            If KeyAscii = 13 Then
                
               dataf.SetFocus
            End If
End Sub

Private Sub datai_LostFocus()
datai.Mask = ""
End Sub

Private Sub dataf_GotFocus()
dataf.Mask = "99/99/99"
dataf.SelLength = 8
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
On Erro GoTo Errocriterio
If KeyAscii = 13 Then
   If emissao.Value = False And vencimento.Value = False Then
      MsgBox "Selecione <Emissão> ou <Vencimento>", vbInformation, "Titulos a Receber"
   ElseIf Trim(datai) = "__/__/__" Or Trim(dataf) = "__/__/__" Or Not IsDate(dataf) Or Not IsDate(datai) Then
          MsgBox "Voce precisa preencher os campos de data", vbCritical, "Contas a Receber"
   Else
       Option5.SetFocus
   End If
   
End If
Exit Sub
Errocriterio:
    MsgBox Err.Description
End Sub

Private Sub dataf_LostFocus()
dataf.Mask = ""
End Sub

Private Sub Emissao_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub



Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

            cmdAdd.SetFocus
            codigocliente = "0"
            
           ' datPrimaryRs.Refresh
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub


Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.Mask = "99/99/99"
MaskEdBox3.SelLength = 8
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
On Error GoTo erroinvalidadt

        If KeyAscii = 13 Then
           If IsDate(MaskEdBox3) = True Then
              datPrimaryrs.RecordSource = "select * from apagar where dataresto=datevalue('" & Date & "') and situacao = 'Q' order by nome "
              datPrimaryrs.Refresh
           Else
                MsgBox "Data invalida !!!!", vbCritical
           End If
           
        End If
        Exit Sub
erroinvalidadt:
        MsgBox Err.Description
End Sub
Private Sub Nome_GotFocus()
    nome.BackColor = &HC0FFFF      ' Amarelo
End Sub

Private Sub Option1_Click()
On Error GoTo errootption1click
        If Len(Trim(nome)) = 0 Then
           datPrimaryrs.RecordSource = "select * from apagar order by nome "
        Else
             datPrimaryrs.RecordSource = "select * from apagar where codcliente='" & codclicons & "' order by nome"
         End If
               datPrimaryrs.Refresh
        Exit Sub
errootption1click:
        MsgBox Err.Description
End Sub

Private Sub Option2_Click()
With datPrimaryrs.Recordset
               If .AbsolutePosition + 1 > 0 Then
                   
                  !tipojuros = 0
                  
                 
               End If
          End With
End Sub

Private Sub MaskEdBox1_GotFocus(Index As Integer)
If datPrimaryrs.Recordset.AbsolutePosition <= 0 Then
  cmdAdd.SetFocus
  Exit Sub
End If
          
            If Index = 0 Then
               MaskEdBox1(0).Mask = "99/99/99"
            End If
             If Index = 1 Then
               MaskEdBox1(1).Mask = "99/99/99"
            End If
            If Index = 7 Then
               MaskEdBox1(7).Mask = "99/99/99"
            End If
            If Index = 2 Then
               MaskEdBox1(2).SelLength = Len(MaskEdBox1(2))
            End If
            MaskEdBox1(Index).SelStart = 0
            MaskEdBox1(Index).SelLength = Len(MaskEdBox1(Index))
            MaskEdBox1(Index).BackColor = &HC0FFFF     ' Amarelo
 
End Sub

Private Sub MaskEdBox1_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
            
            If Index >= 0 And Index <= 2 Then
               MaskEdBox1(Index + 1).SetFocus
               If Index = 2 Then
                  sstab1.Tab = 2
               End If
            ElseIf Index >= 3 And Index <= 4 Then
               MaskEdBox1(Index + 1).SetFocus
            ElseIf Index = 7 Then
                    txtFields(4).SetFocus
            Else
                    cmdUpdate.SetFocus
            End If
            End If
End Sub

Private Sub MaskEdBox1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus(Index As Integer)
On Error GoTo skjsjhsdj
            If Index = 0 Then
               MaskEdBox1(0).Mask = ""
            End If
            If Index = 1 Then
               MaskEdBox1(1).Mask = ""
            End If
                           
             If Index = 1 Then
               MaskEdBox1(1).Mask = ""
               If Trim(MaskEdBox1(1)) = "__/__/__" Then
                  MsgBox "Preenchimento obrigatório", vbCritical, "Contas a Receber"
                  MaskEdBox1(1) = ""
                  MaskEdBox1(1).Mask = "99/99/99"
                  MaskEdBox1(1).SetFocus
                  Exit Sub
               ElseIf Not IsDate(MaskEdBox1(1)) Then
                        MsgBox "Data inválida !!", vbInformation, "Contas a Pagar"
                        MaskEdBox1(1).Mask = ""
                        MaskEdBox1(1) = ""
                        MaskEdBox1(1).Mask = "99/99/99"
                        MaskEdBox1(1).SetFocus
                        
               Else
                  If IsNull(datPrimaryrs.Recordset!dataresto) And IsDate(MaskEdBox1(1)) Or datPrimaryrs.Recordset!vencimento = datPrimaryrs.Recordset!dataresto Then
                     datPrimaryrs.Recordset!dataresto = MaskEdBox1(1)
                  End If
               End If
            End If
            If Index = 2 Then
                If IsNull(datPrimaryrs.Recordset!valorrestante) Or datPrimaryrs.Recordset!valorrestante = datPrimaryrs.Recordset!valor Then
                   datPrimaryrs.Recordset!valorrestante = MaskEdBox1(2)
                   datPrimaryrs.Recordset!situacao = "N"
                End If
            End If
                       MaskEdBox1(Index).BackColor = &H80000005
            Exit Sub
            
            
skjsjhsdj:
            MsgBox Err.Description
            
End Sub


Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo erronomekeyup
             
 If KeyCode >= 32 Then
               With datPrimaryrs.Recordset
                     
                     datPrimaryrs.RecordSource = "select * from apagar where nome LIKE '" & nome & "%'"
                     datPrimaryrs.Refresh
                   
               
               'DBGrid2.Visible = True
               nome.SetFocus
            
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               DBGRID1.SetFocus
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
            Else
                
               
            End If
               End With
            End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
            Exit Sub
erronomekeyup:
            MsgBox Err.Description

End Sub

Private Sub Option3_Click()
'On Error GoTo errooption4click
              
               
               If Len(Trim(nome)) = 0 Then
                  With datPrimaryrs.Recordset
                      
                  
                  .Filter = "dataresto <=" & Date & "And !situacao <> 'Q' "
                                  

                  End With
               Else
                  With datPrimaryrs.Recordset
                       .Filter = "dataresto <=" & Date & "And !situacao <> 'Q' And !codcliente ='" & codclicons
                         
                         
                         
                       
                  End With
               End If
                
               datPrimaryrs.Refresh
Exit Sub
errooption4click:
MsgBox Err.Description
End Sub

Private Sub Option4_Click()
On Error GoTo errooption4click
              
               
               If Len(Trim(nome)) = 0 Then
                  
                               'If !dataresto > Date And situacao <> "Q" Then
                   
                   
               Else
                
                               'If !dataresto > Date And !situacao <> "Q" And !codcliente = codclicons Then
                             
               End If
                
               datPrimaryrs.Refresh
Exit Sub
errooption4click:
MsgBox Err.Description
End Sub

Private Sub Option5_Click()
             
              FiltraPorPagamento ("N")
End Sub

Private Sub Option5_GotFocus()
            Option5_Click
End Sub

Private Sub Option6_Click()
FiltraPorPagamento ("P")
End Sub

Private Sub Option7_Click()
FiltraPorPagamento ("A")
End Sub

Private Sub Option8_Click()
FiltraPorPagamento ("T")
End Sub
Sub FiltraPorPagamento(cTipoSitupag As String)
On Error GoTo ERROFILTRO
If Not IsDate(datai) Then
      Select Case cTipoSitupag
             
             Case "A"
                 If Len(Trim(nome)) = 0 Then
                    If Option4.Value = True Then
                       datPrimaryrs.RecordSource = "select * from apagar where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'A'   order by nome "
                    ElseIf Option3.Value = True Then
                       datPrimaryrs.RecordSource = "select * from apagar where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'A' order by nome "
                    ElseIf Option1.Value = True Then
                       datPrimaryrs.RecordSource = "select * from apagar where  situacao = 'A' order by nome "
                    End If
                 Else
                    If Option4.Value = True Then
                       datPrimaryrs.RecordSource = "select * from apagar where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    ElseIf Option3.Value = True Then
                       datPrimaryrs.RecordSource = "select * from apagar where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    ElseIf Option1.Value = True Then
                       datPrimaryrs.RecordSource = "select * from apagar where  situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                 End If
             Case "N"
                   If Len(Trim(nome)) = 0 Then
                      If Option4.Value = True Then
                         datPrimaryrs.RecordSource = "select * from apagar where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                      ElseIf Option3.Value = True Then
                         datPrimaryrs.RecordSource = "select * from apagar where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryrs.RecordSource = "select * from apagar where  situacao = 'N' order by nome "
                      End If
                   Else
                      If Option4.Value = True Then
                         datPrimaryrs.RecordSource = "select * from apagar where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option3.Value = True Then
                         datPrimaryrs.RecordSource = "select * from apagar where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryrs.RecordSource = "select * from apagar where  situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                      End If
                   End If
             Case "P"
                   If Len(Trim(nome)) = 0 Then
                      If Option4.Value = True Then
                         datPrimaryrs.RecordSource = "select * from apagar where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' order by nome "
                      ElseIf Option3.Value = True Then
                              datPrimaryrs.RecordSource = "select * from apagar where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryrs.RecordSource = "select * from apagar where   situacao = 'Q' order by nome "
                      End If
                 Else
                      If Option4.Value = True Then
                         datPrimaryrs.RecordSource = "select * from apagar where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option3.Value = True Then
                              datPrimaryrs.RecordSource = "select * from apagar where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryrs.RecordSource = "select * from apagar where   situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                      End If
                 End If
             Case "T"
                If Len(Trim(nome)) = 0 Then
                
                  datPrimaryrs.RecordSource = "select * from apagar  order by nome "
               Else
                  datPrimaryrs.RecordSource = "select * from apagar where  codcliente='" & codclicons & "'" & " order by nome "
               End If
      End Select
      datPrimaryrs.Refresh
      
Else 'Usa as datas

             If emissao.Value = True Then
              Select Case cTipoSitupag
                Case "A"
                    If Len(Trim(nome)) = 0 Then
                       datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' order by nome "
                    Else
                       datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "N"
                    If Len(Trim(nome)) = 0 Then
                       datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                    Else
                       datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "P"
                     If Len(Trim(nome)) = 0 Then
                        datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "'and situacao = 'Q' order by nome "
                     Else
                        datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                     End If
                Case "T"
                     If Len(Trim(nome)) = 0 Then
                        datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' order by nome "
                     Else
                        datPrimaryrs.RecordSource = "select * from apagar where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and codcliente='" & codclicons & "'" & " order by nome "
                     End If
              End Select
             ElseIf vencimento.Value = True Then
                 Select Case cTipoSitupag
                Case "A"
                    If Len(Trim(nome)) = 0 Then
                      datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' order by nome "
                    Else
                      datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "N"
                    If Len(Trim(nome)) = 0 Then
                       datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                    Else
                       datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "P"
                     If Len(Trim(nome)) = 0 Then
                        datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'Q' order by nome "
                     Else
                        datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                     End If
                Case "T"
                     If Len(Trim(nome)) = 0 Then
                        datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "'order by nome "
                     Else
                        datPrimaryrs.RecordSource = "select * from apagar where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <=" & Format(dataf, "mm/dd/yy") & "'  and codcliente='" & codclicons & "'" & " order by nome "
                     End If
                End Select
             End If
    
      datPrimaryrs.Refresh
End If
Exit Sub
ERROFILTRO:
MsgBox Err.Description
End Sub

Private Sub Nome_LostFocus()
nome.BackColor = &H80000005   ' Amarelo
End Sub

Private Sub opcao_Click()
For i = 0 To 1
    
      If i = OPCAO.ListIndex Then
         OPCAO.Selected(i) = True
      Else
         OPCAO.Selected(i) = False
      End If
      
      
    
     
Next
End Sub

Private Sub opcao_DblClick()
On Error GoTo dkjfdkj

nRet = IIf(OPCAO.Selected(0) = True, "SIM", IIf(OPCAO.Selected(1) = True, "NAO", ""))
If nRet <> "" Then
   With datPrimaryrs.Recordset
        If .AbsolutePosition > 0 Then
           !mostrar = nRet
           .Update
           .MoveNext
        End If
   End With
End If
OPCAO.Visible = False


Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub opcao_ItemCheck(Item As Integer)
For i = 0 To 1
    If i <> Item Then
       OPCAO.Selected(i) = False
    End If
     
Next
End Sub

Private Sub OPCAO_LostFocus()
OPCAO.Visible = False
End Sub

Private Sub situacao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   DATACI.SetFocus
End If
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdjsajhsjh

If KeyCode >= 32 Then
               With datPrimaryrs.Recordset
                     
                    
                     datPrimaryrs.RecordSource = "select * from apagar where TITULO LIKE '" & Text2 & "%'"
                     datPrimaryrs.Refresh
               'DBGrid2.Visible = True
               
            
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               DBGRID1.SetFocus
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
            Else
                
             
            End If
               End With
            End If
            Exit Sub
sdjsajhsjh:
            MsgBox Err.Description
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo erroactive
If Index = 3 Then
             datPrimaryrs.Caption = "Registro " & datPrimaryrs.Recordset.AbsolutePosition + 1
           If datPrimaryrs.Recordset.AbsolutePosition > 0 Then
              
            If IsNull(datPrimaryrs.Recordset!valorrestante) Then
               totalapagar = 0
            Else
                    
               totalapagar = datPrimaryrs.Recordset!valorrestante
            End If
            cSituacaoTitulo = datPrimaryrs.Recordset!situacao
            If cSituacaoTitulo = "Q" Then
               Text1 = "QUITADO"
               
            ElseIf cSituacaoTitulo = "A" Then
               Text1 = "AMORTIZADO"
               dataresto = datPrimaryrs.Recordset!dataresto
               
            Else
               Text1 = "EM ABERTO"
              
            End If
            
            If UCase(Text1) = "QUITADO" Then
                
                
               Label16 = "DATA DO PAGAMENTO"
               Label12 = "VALOR PAGO"
                
               Dim clDataPagamento As New Collection
               Set clDataPagamento = DatasDoPagamentoDoTitulo(txtFields(3), Form1.lojaAtual.ConnectionString)
                
               MaskEdBox2 = ""
               saldorestante.Visible = True
               
               If clDataPagamento.Count > 0 Then
                  MaskEdBox2 = clDataPagamento(1)
                  saldorestante = clDataPagamento(2)
               End If
               Exit Sub
            Else
               Label16.Visible = True
               Label12 = "Saldo Restante"
               Label16 = "Data Pgto Restante"
               Label12.Visible = True
               MaskEdBox2.Visible = True
               saldorestante.Visible = True
            End If
            cliente = dbcombo1
            titulo = datPrimaryrs.Recordset!titulo
            digito = datPrimaryrs.Recordset!digito
            
            NTOTALPAGO = 0
            tabela.RecordSource = "select * from baixapag where CODIGO=" & Val(txtFields(3))
            tabela.Refresh
             
            With tabela.Recordset

                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          If Not IsNull(!valorpago) Then
                             NTOTALPAGO = NTOTALPAGO + !valorpago
                          End If
                          .MoveNext
                    Wend
                    .MoveFirst
                    totalpago = NTOTALPAGO
                 Else
                   totalpago = 0
                 End If
                 
            End With
            
             

          
           valorpgtohoje = CalculoParaPagamento(Date)
           jurosHoje = CalculoJuros(Date)
           diasatraso = calcDias(Date)
            
            sstab1.Tab = 0
           'saldorestante = datPrimaryRs.Recordset!Valor - CCur(totalpago)
           End If
End If
           Exit Sub
erroactive:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub txtFields_GotFocus(Index As Integer)

        On Error GoTo dkfjkfj
        If datPrimaryrs.Recordset.AbsolutePosition <= 0 Then
           
           cmdAdd.SetFocus
           
        End If
        txtFields(Index).BackColor = &HC0FFFF
Exit Sub
dkfjkfj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo rkjrjkr
            If KeyAscii = 13 Then
              
               If Index = 2 Then
                  If Len(Trim(txtFields(2))) > 0 Then
                  With data1.Recordset
                  .MoveFirst
                  .Find ("codigo='" & txtFields(2) & "'")
                  If .EOF Then
                     MsgBox "Fornecedor não cadastrado", vbCritical, "A Pagar "
                     txtFields(2).SetFocus
                  Else
                      dbcombo1 = !nome
                      txtFields(4).SetFocus
                  End If
                  End With
                  Else
                       dbcombo1.SetFocus
                  End If
               ElseIf Index = 0 Then
                    txtFields(1).SetFocus
               ElseIf Index = 1 Then
                       txtFields(2).SetFocus
               ElseIf Index = 5 Then
                      MaskEdBox1(7).SetFocus
               ElseIf Index = 4 Then
                 If Len(Trim(txtFields(4))) > 0 Then
                  With data2.Recordset
                  .MoveFirst
                  .Find ("numerobanco='" & txtFields(4) & "'")
                  If .EOF Then
                     MsgBox "Banco não cadastrada", vbCritical, "A Pagar"
                     txtFields(4).SetFocus
                  Else
                      dbcombo2 = !nome
                      MaskEdBox1(0).SetFocus
                  End If
                  End With
                 Else
                     dbcombo2.SetFocus
                 End If
               ElseIf Index = 4 Then
                      cmdUpdate.SetFocus
               End If
            End If
            Exit Sub
rkjrjkr:
            MsgBox Err.Description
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
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub vencimento_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           datai.SetFocus
        End If
End Sub

Private Sub vencimento_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Function CalcJuros(nValorDoc As Currency, dVencimento As Date) As Currency
     
     data4.Recordset.MoveFirst
     
     nJuros = data4.Recordset!juros
     nIncidencia = data4.Recordset!incidencia
     nTipoJuros = data4.Recordset!tipo
               
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, Date)
               Else
                  nDiasAtraso = DateDiff("m", dVencimento, Date)
               End If
               
               If nDiasAtraso > 0 Then
                  If nTipoJuros = 1 Then
                     nValorJuros = nJuros * nDiasAtraso
                  Else
                     nValorJuros = ((nValorDoc * nJuros) / 100) * nDiasAtraso
                  End If
               Else
                  nValorJuros = 0
               End If
               CalcJuros = nValorJuros
End Function
 

Private Sub txtFields_LostFocus(Index As Integer)
 txtFields(Index).BackColor = &HFFFFFF
End Sub
Function DatasDoPagamentoDoTitulo(nCodigoDuplicata As Long, cStringConn As String) As Collection
On Error GoTo skdsdjsk

Dim cnConexao As New ADODB.Connection
Dim rstTMP As New ADODB.Recordset
Dim clDataPagamento As New Collection
Dim dDataPg As Date
Dim nValorPago As Currency
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConn
Set rstTMP = cnConexao.Execute("select VALORPAGO,datapagamento from baixapag where codigo=" & nCodigoDuplicata & " and  not datapagamento is null")
With rstTMP
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              dDataPg = !datapagamento
              nValorPago = !valorpago
              clDataPagamento.Add dDataPg
              clDataPagamento.Add nValorPago
              .MoveNext
        Wend
     End If
End With

Set DatasDoPagamentoDoTitulo = clDataPagamento

Exit Function
skdsdjsk:
MsgBox Err.Description
Resume Next
End Function
