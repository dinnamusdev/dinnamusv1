VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form FormasPG 
   BackColor       =   &H00E7F2F5&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Forma de Pagamento"
   ClientHeight    =   4755
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   11655
   ClipControls    =   0   'False
   Icon            =   "FormasPG.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4755
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.ComboBox cbCaixas 
      Height          =   315
      Left            =   9120
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   313
      Width           =   2295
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
      Left            =   10560
      TabIndex        =   4
      Top             =   720
      Width           =   850
   End
   Begin VB.CommandButton Command5 
      Caption         =   "&Mudar Data"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   6195
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2250
      Width           =   1230
   End
   Begin VB.CommandButton Command2 
      Caption         =   "A&pagar Forma"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   5745
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   720
      Width           =   1680
   End
   Begin MSDataGridLib.DataGrid dbgrid3 
      Bindings        =   "FormasPG.frx":1CFA
      Height          =   1275
      Left            =   300
      TabIndex        =   6
      Top             =   975
      Width           =   7125
      _ExtentX        =   12568
      _ExtentY        =   2249
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14286847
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
         MarqueeStyle    =   0
         BeginProperty Column00 
            Locked          =   -1  'True
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   2505,26
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1725,165
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox vlinformado 
      Height          =   300
      Left            =   1920
      TabIndex        =   12
      Top             =   4200
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
   Begin MSMask.MaskEdBox vlAreceber 
      Height          =   300
      Left            =   4710
      TabIndex        =   13
      Top             =   4200
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
   Begin MSMask.MaskEdBox MaskEdBox3 
      DataField       =   "data"
      DataSource      =   "data7"
      Height          =   285
      Left            =   3480
      TabIndex        =   18
      Top             =   2505
      Visible         =   0   'False
      Width           =   1545
      _ExtentX        =   2725
      _ExtentY        =   503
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
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "FormasPG.frx":1D0E
      Height          =   1680
      Left            =   300
      TabIndex        =   7
      Top             =   2505
      Width           =   7125
      _ExtentX        =   12568
      _ExtentY        =   2963
      _Version        =   393216
      BackColor       =   14286847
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
            ColumnWidth     =   1709,858
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2670,236
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2115,213
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "FormasPG.frx":1D22
      Height          =   3465
      Left            =   7560
      TabIndex        =   5
      Top             =   720
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   6112
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14286847
      ForeColor       =   0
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Opções de Pagamento - F7               "
      ColumnCount     =   2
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2340,284
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc data11 
      Height          =   330
      Left            =   3360
      Top             =   3120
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
      RecordSource    =   "SELECT * FROM TiposdePagamentos WHERE Codigo = NULL"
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
      Height          =   330
      Left            =   240
      Top             =   4440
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
      RecordSource    =   "select * from parcorc where idunico IS NULL"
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
   Begin MSAdodcLib.Adodc data5 
      Height          =   330
      Left            =   240
      Top             =   4440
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
      RecordSource    =   "select * from pagtoorc where idunico IS NULL"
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
   Begin MSAdodcLib.Adodc consulta 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc baixarec 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc Cartoes 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc dtParcelas 
      Height          =   330
      Left            =   240
      Top             =   4440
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
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc historico 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc Orcamento 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin VB.CommandButton btConfirmar 
      Caption         =   "&Confirmar - F2"
      Height          =   320
      Left            =   7560
      TabIndex        =   8
      Top             =   4200
      Width           =   1935
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Cancela&r - ESC"
      Height          =   320
      Left            =   9480
      TabIndex        =   9
      Top             =   4200
      Width           =   1935
   End
   Begin VB.Label Label12 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00FFFFFF&
      Height          =   4665
      Left            =   0
      TabIndex        =   26
      Top             =   0
      Width           =   180
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00FFFFFF&
      Height          =   4785
      Left            =   11520
      TabIndex        =   25
      Top             =   0
      Width           =   180
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   0
      TabIndex        =   24
      Top             =   4560
      Width           =   11580
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   11580
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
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
      Left            =   3915
      TabIndex        =   22
      Top             =   350
      Width           =   735
   End
   Begin VB.Label lbCliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4770
      TabIndex        =   2
      Top             =   320
      Width           =   3255
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor:"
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
      Left            =   2010
      TabIndex        =   21
      Top             =   350
      Width           =   570
   End
   Begin VB.Label lbValor 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2700
      TabIndex        =   1
      Top             =   320
      Width           =   1095
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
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
      Left            =   300
      TabIndex        =   20
      Top             =   350
      Width           =   735
   End
   Begin VB.Label lbCodigo 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1095
      TabIndex        =   0
      Top             =   320
      Width           =   795
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Caixa |F5|"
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
      Left            =   8145
      TabIndex        =   19
      Top             =   350
      Width           =   930
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Descrição das Parcelas"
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
      Height          =   300
      Left            =   300
      TabIndex        =   17
      Top             =   2235
      Width           =   7125
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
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
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   3090
      TabIndex        =   16
      Top             =   4200
      Width           =   1620
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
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
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   300
      TabIndex        =   15
      Top             =   4200
      Width           =   1620
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Forma de Pagamento - F8"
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
      Height          =   300
      Left            =   300
      TabIndex        =   14
      Top             =   705
      Width           =   7125
   End
End
Attribute VB_Name = "FormasPG"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Revenda_Comissao As Currency
Public Revenda_PrestouConta As Currency

Public Revenda_nValorVendido As Currency
Public nCodigoVendedorRevenda As Double
Public nCodigoRevendedor As Double
Public clNotasFaturadas As New Collection
Private cvDataPagtoDuplicata As New Metodos_Aux.CapturaValores
Public vFormulario As String
Public nFilial As Integer
Public vNomeCliente As String
Public vCodCliente As Double
Public vCodigoControle As Double
Public cParcela  As String
Public vValorPG As Currency
Public vDataPG As String
Public Cod_Orcamento As String
Public Cod_Controle_Caixa As String
Public Cod_Operador_Caixa As Integer
Public Cod_Objeto_Caixa As Integer
Private naofaz As String
Public dPrimeiroVencimento As Date
Public nParcelasAReceber As Integer

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyF5 Then
        cbCaixas.SetFocus
        cbCaixas.SelLength = Len(cbCaixas.Text)
    ElseIf KeyCode = vbKeyF2 Then
        btConfirmar_Click
    ElseIf KeyCode = vbKeyF7 Then
        grdDataGrid.SetFocus
    ElseIf KeyCode = vbKeyF8 Then
        dbgrid3.SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        Command3_Click
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btConfirmar_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub codpg_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjkdfkjdf
    
    Atalhos KeyCode, Shift
    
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

Private Sub Command3_Click()
    If MsgBox("Confirma a saída da tela de Recebimento?", vbInformation + vbYesNo, "Automação DinnamuS") = vbYes Then
        PagarDoc.Processo_Concluido = False
        Unload Me
    End If
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub dbgrid2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub dbgrid3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sshsh
    
    If KeyCode = 13 And Val(vlinformado) > Val(vlAreceber) Then
        dbgrid3.SetFocus
        'dbgrid3.Columns(2).CellText (0)
        grdDataGrid.SetFocus
        Exit Sub
    End If
    Atalhos KeyCode, Shift

Exit Sub
sshsh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo sshsh
If naofaz <> "S" Then
    PagarDoc.Processo_Concluido = False
    If Len(Trim(vCodigoControle)) >= 0 Then
        lbCodigo = vCodigoControle
    Else
        MsgBox "Codigo do pagamento inválido.", vbInformation, "DinnamuS"
        Unload Me
        Exit Sub
    End If
    If Len(vValorPG) >= 0 Then
        lbValor = vValorPG
    Else
        MsgBox "Valor do pagamento inválido.", vbInformation, "DinnamuS"
        Unload Me
        Exit Sub
    End If
    If Len(vNomeCliente) >= 0 Then
        lbCliente = vNomeCliente
    Else
        MsgBox "Nome do cliente inválido.", vbInformation, "DinnamuS"
        Unload Me
        Exit Sub
    End If

    consulta.RecordSource = "SELECT codigo, nome FROM caixas WHERE loja=" & RetornaCodigoLojaMatriz & " AND isnull(Status,'A')='A' and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")" & " ORDER BY codigo"
    consulta.Refresh
    With consulta.Recordset
        If .RecordCount > 0 Then
            While Not .EOF
                vCodcaixa = CInt(!Codigo)
                vNomecaixa = Trim(!nome)
                cbCaixas.AddItem CStr(vCodcaixa) & " - " & vNomecaixa
                .MoveNext
            Wend
            cbCaixas.ListIndex = 0
        Else
            MsgBox "Não existe nenhum caixa aberto no momento.", vbInformation, "Consulta de Caixa"
            Unload Me
        End If
    End With
    cbCaixas.SetFocus
    
    Orcamento.RecordSource = "select * from dadosorc where codigo IS NULL"
    Orcamento.Refresh
    Cod_Orcamento = Trim(vCodigoControle)
    With Orcamento.Recordset
        .AddNew
        !Codigo = GerarNovoCodigoTabela(Orcamento.ConnectionString, "dadosorc")
        !codigocotacao = Cod_Orcamento
        !Feito = "N"
        !Data = date
        !Hora = Str(Time)
        !loja = Form1.lojaAtual.Recordset!Codigo
        !nomemov = "Pagameto de Crediário"
        !tipomov = "S"
        !CodCliente = vCodCliente
        !cliente = vNomeCliente
        !codmov = 2
        !valor = vValorPG
        .Update
        Cod_Orcamento = !Codigo
        .Update
    End With

    vlinformado = 0
    vlAreceber = 0
    
    If vFormulario = "PagarDoc" Or vFormulario = "PagamentoRec" Then
        data11.RecordSource = "select * from [TiposdePagamentos] where destino<>'Contas a Pagar' and destino<>'Cheques Emitidos' AND destino<>'Pagto Cartao' AND destino<>'Saida Caixa' AND (Bloqueado <> 1) OR (Bloqueado IS NULL) AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " and bloqueado =0 ORDER BY grupoforma"
        data11.Refresh
    Else
        data11.RecordSource = "select * from [TiposdePagamentos] where destino<>'Contas a Pagar' and destino<>'Cheques Emitidos' AND destino<>'Pagto Cartao' AND destino<>'Saida Caixa' AND (Bloqueado <> 1) OR (Bloqueado IS NULL) AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " and bloqueado=0"
        data11.Refresh
    End If
    
    vlinformado = 0
    vlAreceber = vValorPG
    
End If
Exit Sub
sshsh:
MsgBox Err.Description
Resume Next
End Sub
Function ValidarRecebimento() As Boolean
On Error GoTo skdjskj
Dim ValorRecebido As Currency
If data5.Recordset.RecordCount > 0 Then
      data5.Recordset.MoveFirst
      While Not data5.Recordset.EOF
            ValorRecebido = ValorRecebido + data5.Recordset.Fields("valor").Value
            
            data5.Recordset.MoveNext
            
      Wend
      
      If vValorPG <> ValorRecebido Then
         MsgBox "Não foi informado o valor total nas formas de pagto", vbExclamation
          Exit Function
      End If

Else
   MsgBox "Não foi informado a format pagto", vbExclamation
   Exit Function
End If
If data7.Recordset.RecordCount > 0 Then
      data7.Recordset.MoveFirst
      ValorRecebido = 0
      While Not data7.Recordset.EOF
            ValorRecebido = ValorRecebido + data7.Recordset.Fields("valor").Value
            
            data7.Recordset.MoveNext
            
      Wend
      
      If vValorPG <> ValorRecebido Then
         MsgBox "Não foi informado o valor total nas parcelas", vbExclamation
          Exit Function
      End If

Else
   MsgBox "Não foi informado a format pagto", vbExclamation
   Exit Function
End If

ValidarRecebimento = True


Exit Function
skdjskj:
MsgBox Err.Description
End Function
Private Sub btConfirmar_Click()
On Error GoTo sshsh

   If data5.Recordset.RecordCount = 0 Then
       MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Venda"
       Exit Sub
   End If
   
   If Not IsNumeric(vlAreceber) Then
      MsgBox "Efetue o recebimento do crediario !!!", vbInformation
      Exit Sub
   End If
   
   If Round2(CCur(vlAreceber), 2) <> 0 And vFormulario <> "frmRevenda" Then
       MsgBox "O saldo a receber desta movimento possue um valor diferente de zero. Corrija e tente novamente", vbInformation
       Exit Sub
   End If
   
   
   If Not ValidarRecebimento Then Exit Sub
   
   
   data5.Recordset.MoveFirst
   data7.Recordset.MoveFirst
   cTipoNota = "O"

   cNomeCli = vNomeCliente

   If data5.Recordset.RecordCount = 0 Then
     With data5.Recordset
          .AddNew
          !Codigo = Cod_Orcamento
          !CodForma = "1"
          !GRUPOFORMA = "Avista"
          !Forma = "1.1"
          !datafat = date
          !valor = totalmov
          !dias = 0
          data5.Recordset.Update
          dbgrid3.SetFocus
     End With
   End If

  With Form1.lojaAtual.Recordset
        nJuros = IIf(IsNull(!juros), 0, !juros)
        nIncidencia = IIf(IsNull(!Incidencia), 0, !Incidencia)
        nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
  End With
    
    

  'If vFormulario <> "frmRevenda" Then
  '  FechaConexaoUniversal , True
  'End If
  If vFormulario <> "frmRevenda" Then
    If Not InicializaConexao(data7.ConnectionString) Then
          TerminaConexao True
          MsgBox cMensagemFalhaRecebCrediario + cMensagemContateOSuporte, vbInformation
          Exit Sub
    End If
  End If
  Dim bRetornoRecebimentoCred As Boolean
  
  bRetornoRecebimentoCred = Recebe_Pagto_Crediario()
  
  If vFormulario <> "frmRevenda" Then
    TerminaConexao Not bRetornoRecebimentoCred
  End If
  
  If vFormulario = "PagarDoc" Then
     PagarDoc.Processo_Concluido = bRetornoRecebimentoCred
     
  ElseIf vFormulario = "frmFaturarNotas" Then
     frmFaturarNotas.Processo_Concluido = bRetornoRecebimentoCred
     
  ElseIf vFormulario = "PagamentoRec" Then
          PagamentoRec.Processo_Concluido = bRetornoRecebimentoCred
  End If

  If Not bRetornoRecebimentoCred Then
     MsgBox cMensagemFalhaRecebCrediario + cMensagemContateOSuporte, vbInformation
  Else
     PagarDoc.nCodigoIdRecebimento = Val(Cod_Orcamento)
     Unload Me
  End If
     
Exit Sub
sshsh:
MsgBox Err.Description

End Sub
Function Recebe_Pagto_Crediario() As Boolean
On Error GoTo dksjdksjk

    Dim dDataPagto As Date
    If vFormulario <> "frmRevenda" Then
    
    If VerificaAcesso("ModifDataDplCli") = 1 Then
        If vFormulario <> "frmFaturarNotas" Then
        Dim clRetorno As New Collection
        Set clRetorno = CapturarDataPagto()
        With clRetorno
             If .Count > 0 Then
                dDataPagto = clRetorno(1)
             Else
                MsgBox "Informe uma data válida", vbExclamation
                Exit Function
             End If
        End With
        Else
            dDataPagto = date
        End If
    Else
        dDataPagto = date
    End If
    
    End If

    
    Dim cNumeroIdRecebimento As String
    Dim cIdBaixaRec As String
    Dim nValorDistribuido As Currency
    Dim nPercentualDesc As Currency
    Dim nValorDescontoRateado As Currency
    Dim nValorDiferencaRateada As Currency
    Dim nValorDescontoRateadoDuplicata As Currency
    Dim bRenegociacao As Boolean
    Dim nValorPago_Rateio  As Currency
    Dim nValorPago_Rateio_Total As Currency
    nValorDistribuido = vValorPG

    cNumeroIdRecebimento = Trim(Cod_Orcamento) '& "-" & Replace(Trim(CStr(vCodigoControle)), "-", "") & "." & cParcela
    If vFormulario <> "frmFaturarNotas" And vFormulario <> "frmRevenda" Then
        With PagarDoc.ctareceber.Recordset
             If .RecordCount > 0 Then
                If .RecordCount > 1 Then
                   If CCur(IIf(Len(Trim(PagarDoc.saldorestante)) = 0, 0, PagarDoc.saldorestante)) > 0 Then
                      bRenegociacao = True
                      If Not Atendimento_RegistraContasAReceber(cNumeroIdRecebimento & "-UD", "1", PagarDoc.codigocli, PagarDoc.DataCombo1, "", "", _
                            PagarDoc.saldorestante, PagarDoc.saldorestante, dDataPagto, PagarDoc.datapgrestante, PagarDoc.datapgrestante, _
                            IIf(IsNull(Form1.lojaAtual.Recordset!TIPO), 0, Form1.lojaAtual.Recordset!TIPO), _
                            IIf(IsNull(Form1.lojaAtual.Recordset!Incidencia), 0, Form1.lojaAtual.Recordset!Incidencia), _
                            IIf(IsNull(Form1.lojaAtual.Recordset!juros), 0, Form1.lojaAtual.Recordset!juros), "N", _
                            Form1.lojaAtual.Recordset!Codigo, Val(cNumeroIdRecebimento)) Then Exit Function
                   Else
                       
                   End If
                 End If
                 nPercentualDesc = Round2(IIf(IsNumeric(PagarDoc.mskDesconto), PagarDoc.mskDesconto, 0) / IIf(IsNumeric(PagarDoc.mskApagar), PagarDoc.mskApagar, 1), 2)
                    
                 
                 
                 While Not .EOF
                        If nPercentualDesc > 0 Then
                           nValorDescontoRateadoDuplicata = Round2((!valor_com_juros_duplicata * nPercentualDesc), 2)
                           nValorDescontoRateado = nValorDescontoRateado + nValorDescontoRateadoDuplicata
                           If .AbsolutePosition = .RecordCount Then
                              nValorDiferencaRateada = nValorDescontoRateado - IIf(IsNumeric(PagarDoc.mskDesconto), PagarDoc.mskDesconto, 0)
                              nValorDescontoRateadoDuplicata = nValorDescontoRateadoDuplicata - nValorDiferencaRateada
                           End If
                        End If
                        If Not bRenegociacao Then
                           If .RecordCount > 1 Then
                               nValorPago_Rateio = !valor_com_juros_duplicata - nValorDescontoRateadoDuplicata
                           Else
                               nValorPago_Rateio = CCur(PagarDoc.mskPago)
                           End If
                        Else
                               nValorPago_Rateio = CCur(PagarDoc.mskPago) * (!valor_com_juros_duplicata / CCur(PagarDoc.mskApagar))
                        End If
                        If Not AtualizaSituacaoDuplicata(!Codigo, !TITULO, !Digito, dDataPagto, _
                                                         nValorPago_Rateio, !valor_juros_duplicata, !valor_com_juros_duplicata, !Valorrestante, _
                                                        IIf(.RecordCount = 1, CCur(IIf(PagarDoc.saldorestante = "", 0, PagarDoc.saldorestante)), 0), _
                                                         CDate(IIf(Not IsDate(PagarDoc.datapgrestante), vDataPG, PagarDoc.datapgrestante)), _
                                                        !DataResto, cNumeroIdRecebimento, nValorDescontoRateadoDuplicata, bRenegociacao) Then
                           Exit Function
                        End If
                        .MoveNext
                Wend
             End If
        End With
    End If
    'cIdBaixaRec = ObtemIDBaixaRec(cNumeroIdRecebimento)
    
    data5.Recordset.MoveFirst
    
    Dim nValorRecebidoFormas As Currency
    While Not data5.Recordset.EOF
             'If data5.Recordset!Destino = "A Receber & Crediario" Or _
             '    data5.Recordset!Destino = "Cartao de Credito" Or _
             '    data5.Recordset!Destino = "Cheques Recebidos" Then
             '
             '     If Not Atendimento_RegistraOcorrenciaCaixa("Doc Nº " & PagarDoc.doc & "." & PagarDoc.parcela, "Entrada", _
             '                                                    data5.Recordset!forma, "P", Date, Form1.lojaAtual.Recordset!Codigo, data5.Recordset!valor, _
             '                                                     cIdBaixaRec & "-R", CStr(Cod_Operador_Caixa), CStr(Cod_Objeto_Caixa), Cod_Controle_Caixa, PagarDoc.doc, PagarDoc.parcela) Then
             '        Exit Function
             '     End If
             'End If
             nValorRecebidoFormas = nValorRecebidoFormas + data5.Recordset.Fields("valor").Value
             If data5.Recordset!destino = "A Receber & Crediario" Then
                data7.Recordset.MoveFirst
                While Not data7.Recordset.EOF
                      If data7.Recordset!controle = data5.Recordset!controle Then
                         cImprimeCarne = data7.Recordset!tipodoc
                         
                         If Not Atendimento_RegistraContasAReceber(cNumeroIdRecebimento, data7.Recordset!parcela, CStr(vCodCliente), _
                                                                     vNomeCliente, data5.Recordset!CodForma, data5.Recordset!Forma, data7.Recordset!valor, _
                                                                     data7.Recordset!valor, CDate(vDataPG), data7.Recordset!Data, data7.Recordset!Data, _
                                                                     CInt(nTipo), CInt(nIncidencia), CCur(nJuros), "N", Form1.lojaAtual.Recordset!Codigo) Then
                             Exit Function
                         End If
    
                       End If
                       data7.Recordset.MoveNext
                 Wend
             ElseIf data5.Recordset!destino = "Cartao de Credito" Then
                     
                    If Not Efetiva_Cartao_RecebimentoCrediario(Cod_Controle_Caixa, cNumeroIdRecebimento, vNomeCliente, Form1.lojaAtual.Recordset!Codigo) Then
                       Exit Function
                    End If
                    
             ElseIf data5.Recordset!destino = "Cheques Recebidos" Then
                     Dim rst_DadosCheques As New ADODB.Recordset
                     Dim nChaveCheque As Double
                     ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Cod_Orcamento & "' and controle ='" & data5.Recordset!controle & "'"
                     ChequesOrc.datPrimaryRs.Refresh
                     data7.Recordset.MoveFirst
                     While Not data7.Recordset.EOF
                          If data7.Recordset!controle = data5.Recordset!controle Then
                             nChaveCheque = ChequesOrc.datPrimaryRs.Recordset!chaveid
                     
                             If Not Atendimento_RegistraCheque(cNumeroIdRecebimento, ChequesOrc.datPrimaryRs.Recordset!orc, _
                                ChequesOrc.datPrimaryRs.Recordset!parcela, data7.Recordset!Data, CDate(vDataPG), data7.Recordset!valor, _
                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!Banco), "", ChequesOrc.datPrimaryRs.Recordset!Banco), IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!conta), "", ChequesOrc.datPrimaryRs.Recordset!conta), _
                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!agencia1), "", ChequesOrc.datPrimaryRs.Recordset!agencia1), IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!numerocheque), "", ChequesOrc.datPrimaryRs.Recordset!numerocheque), "0", "A DEPOSITAR", _
                                data7.Recordset!Data, Form1.lojaAtual.Recordset!Codigo, CStr(vCodCliente), ChequesOrc.datPrimaryRs.Recordset!CPFCLIENTE, _
                                vNomeCliente, vNomeCliente, ChequesOrc.datPrimaryRs.Recordset!CPFCLIENTE) Then
                                Exit Function
                             End If
                             
                             Set rst_DadosCheques = cnConexaoUniversal.Execute("select chaveid from cheques where numero='" & cNumeroIdRecebimento & "' and orc='" & ChequesOrc.datPrimaryRs.Recordset!orc & "' and parcela='" & ChequesOrc.datPrimaryRs.Recordset!parcela & "'")
                              
                             If rst_DadosCheques.RecordCount > 0 Then
                                nChaveCheque = rst_DadosCheques!chaveid
                             Else
                                Exit Function
                             End If
                             If Not Atendimento_RegistraOcorrenciaInicialCheque(nChaveCheque, "0", "A DEPOSITAR", _
                                    data7.Recordset!Data, ChequesOrc.datPrimaryRs.Recordset!valor) Then
                                    Exit Function
                             End If
                                                          
                             ChequesOrc.datPrimaryRs.Recordset.MoveNext
                             
                         End If
                         data7.Recordset.MoveNext
                    Wend
                           
                             
             'ElseIf data5.Recordset!Destino = "Caixa" Then
             '       data7.Recordset.MoveFirst
             '       While Not data7.Recordset.EOF
             '             If data7.Recordset!Data = Date And data7.Recordset!controle = data5.Recordset!controle Then
             '                nValor = data7.Recordset!valor
             '
             '                If Not Atendimento_RegistraOcorrenciaCaixa("Doc Nº " & PagarDoc.doc & "." & PagarDoc.parcela, "Entrada", _
             '                                                    data5.Recordset!forma, "P", Date, Form1.lojaAtual.Recordset!Codigo, data5.Recordset!valor, _
             '                                                    cIdBaixaRec & "-R", Cod_Operador_Caixa, CStr(Cod_Objeto_Caixa), Cod_Controle_Caixa, PagarDoc.doc, PagarDoc.parcela) Then
             '                  Exit Function
             '               End If
             '             End If
             '             data7.Recordset.MoveNext
             '        Wend
             End If
        If Not data5.Recordset.EOF Then
          data5.Recordset.MoveNext
        End If
    Wend
    Dim nDescontoOp As Currency
    
    If vFormulario = "PagarDoc" Then
       nDescontoOp = PagarDoc.mskDesconto
    ElseIf vFormulario = "frmFaturarNotas" Then
           nDescontoOp = frmFaturarNotas.txtDesconto
    End If
      
    If Not Cria_Dadosorc_Recebimento_Crediario(CDbl(Cod_Orcamento), Cod_Operador_Caixa, Cod_Objeto_Caixa, Cod_Controle_Caixa, cNumeroIdRecebimento, nFilial, nDescontoOp, IIf(vFormulario = "frmFaturarNotas", vFormulario, ""), nCodigoRevendedor) Then
       Exit Function
    End If
    
    If vFormulario = "frmFaturarNotas" Then
       Dim cLista As String
       cLista = ""
       For i = 1 To clNotasFaturadas.Count
           cLista = cLista & clNotasFaturadas(i) & IIf(i < clNotasFaturadas.Count, ",", "")
       Next
        
       cnConexaoUniversal.Execute ("update dadosorc set faturada=1,codigodocfaturado=" & CDbl(Cod_Orcamento) & " where codcliente=" & vCodCliente & " and isnull(faturada,0)=0 and marcarfaturada=1 and recebido='S' and codigo in (" & cLista & ")")
       
    ElseIf vFormulario = "frmRevenda" Then
    
    
        If Revenda_nValorVendido = 0 Then
           Dim rstTmp As New ADODB.Recordset
           Set rstTmp = cnConexaoUniversal.Execute("select isnull(prestouconta,0) prestouconta  from revendedor where codigo=" & nCodigoRevendedor)
           If rstTmp.Fields("prestouconta").Value - nValorRecebidoFormas < 0 Then
              cnConexaoUniversal.Execute "update revendedor set prestouconta = 0 where codigo=" & nCodigoRevendedor
           Else
              cnConexaoUniversal.Execute "update revendedor set prestouconta = isnull(prestouconta,0) - " & FormatarNumeroQuery(nValorRecebidoFormas) & " where codigo=" & nCodigoRevendedor
              
             
              nCodigoProcessamento = GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "Revenda_Processamento")
           
              cnConexaoUniversal.Execute "insert into Revenda_Processamento(CODIGORECEBIMENTO,prestouconta, CodigoProcessamento,DataProcessamento,codigorevendedor,qtdevolvidos,QtVendidos,CodigoVendedor) values (" & Cod_Orcamento & "," & FormatarNumeroQuery(nValorRecebidoFormas) & "," & nCodigoProcessamento & ",'" & Format(date, "mm/dd/yy") & "'," & nCodigoRevendedor & "," & 0 & "," & 0 & "," & nCodigoVendedorRevenda & ")"

              
           End If
           
           
           'cnConexaoUniversal.Execute "insert into revenda_processamento(CodigoProcessamento,CodigoRecebimento,CodigoRevendedor,DataProcessamento,CodigoVendedor,Comissao,prestouconta) values ()"
           
           
           Revenda_nValorVendido = nValorRecebidoFormas
        End If
        
        
        If Not frmRevenda.Revenda_AtualizarSaldo_Revendedor(frmRevenda.dcVendedor.BoundText, Form1.lojaAtual.Recordset.Fields("codigo").Value, -CCur(Revenda_nValorVendido)) Then Exit Function
        
        cnConexaoUniversal.Execute "update dadosorc set codoperador ='" & nCodigoVendedorRevenda & "' where codigo=" & Cod_Orcamento
        
        Revenda_nValorVendido = 0
        'cnConexaoUniversal.Execute "update pagtoorc set valor = isnull(valor,0) - " & rstItens.Fields("total").Value & " where codigo=" & rstItens.Fields("codigo").Value
        
        frmRevenda.nCodigoRecebimento = CDbl(Cod_Orcamento)
        
    End If
    
    Recebe_Pagto_Crediario = True

Exit Function
dksjdksjk:
MsgBox Err.Description
Resume Next
 
End Function

Private Sub Incluir_cheque(ByVal cOrc, ByVal nParcela, ByVal dEmisao, ByVal dDepositar, ByVal nValor, ByVal cNomeCliente, ByVal cTitular, ByVal cCPFCliente, ByVal cCPFtitular, ByVal cCodCliente, ByVal cControle)
On Error GoTo skdjskj

          With ChequesOrc.datPrimaryRs.Recordset
               .AddNew
               !orc = cOrc
               !chaveid = GerarNovoCodigoTabela(ChequesOrc.datPrimaryRs.ConnectionString, "chequesorcamento")
               !parcela = nParcela
               !depositar = dEmisao
               !depositar = dDepositar
               !valor = nValor
               !NomeCliente = cNomeCliente
               !titular = cTitular
               !cpftitular = cCPFCliente
               !CPFCLIENTE = cCPFtitular
               !CodCliente = cCodCliente
               !controle = cControle
               .Update
           End With
Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Incluir_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista)
On Error GoTo kdjskjsd

        With data7.Recordset 'data7 -> parcorc
             .AddNew
             !Idunico = GerarNovoCodigoTabela(data7.ConnectionString, "parcorc")
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
        
Exit Sub
kdjskjsd:
MsgBox Err.Description
 
End Sub

Private Sub Alterar_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista)
On Error GoTo kdjskjsd

        With data7.Recordset
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub

Function GeraCartao() As Boolean
On Error GoTo dkdfkj
    Cartoes.Refresh
    With Cartoes.Recordset
        consulta.RecordSource = "select max(codigovenda) as expr1 from vendascartao"
        consulta.Refresh
        consulta.Recordset.MoveFirst
        If IsNull(consulta.Recordset!EXPR1) Then
           nCodigoVenda = 1
        Else
           nCodigoVenda = consulta.Recordset!EXPR1 + 1
        End If
        consulta.RecordSource = "select * from vendascartao where codigovenda=null"
        consulta.Refresh
              If .RecordCount > 0 Then
                 .MoveFirst
                 .Find ("codigocartao=" & data5.Recordset!Cartao)
                 If .EOF Then
                    Exit Function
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
                                  If !destino = "Cartao de Credito" And !controle = data5.Recordset!controle Then
                                     nTotalParcelas = nTotalParcelas + 1
                                  End If
                                  .MoveNext
                            Wend
                         End If
                    End With
                    With consulta.Recordset
                         .AddNew
                         !CodigoVenda = nCodigoVenda
                         !doc = vCodigoControle
                         !emissao = date
                         !nomecartao = Cartoes.Recordset!nome
                         !codigocartao = data5.Recordset!Cartao
                         !NumerodeParcelas = nTotalParcelas
                         !valornominal = data5.Recordset!valor
                         !avista = IIf(data5.Recordset!avista = "S", True, False)
                         !intervalo = interv
                         !Percentual = nPerc
                         !NomeCliente = vNomeCliente
                         !loja = Form1.lojaAtual.Recordset!Codigo
                         .Update
                         nCodId = !Idunico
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
                    nParcelaNominal = CCur(data5.Recordset!valor) / nTotPar
                    dDataBase = date
                    nDiasInt = Cartoes.Recordset!intervalo
                    data7.Recordset.MoveFirst
                    dtParcelas.Refresh
                    While Not data7.Recordset.EOF
                          If data7.Recordset!controle = data5.Recordset!controle Then
                          With dtParcelas.Recordset
                                .AddNew
                                !CodigoVenda = nCodigoVenda
                                !parcela = nParcela
                                dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                                DiaUtil = "N"
                                ESabado = "N"
                                EDomingo = "N"
                                EFeriado = "N"
                                While DiaUtil = "N"
                                           feriados.RecordSource = "select * from feriado where diaferiado=" & Format(dDiaVencimento, "mm/dd/yy")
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
                                !valor = nParcelaNominal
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
Exit Function
dkdfkj:
MsgBox Err.Description
Resume Next
End Function

Private Sub cbCaixas_Change()
On Error GoTo Erro
Dim vCodcaixa As Integer
Dim vNomecaixa As String
Dim vCodOperadorCX As Integer
Dim Arr As Variant

    Arr = Split(cbCaixas.Text, " - ", 2)
    vCodcaixa = CInt(Arr(0))
    vNomecaixa = CStr(Arr(1))
    consulta.RecordSource = "SELECT * FROM caixas WHERE codigo=" & vCodcaixa & " AND Loja=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY codigo"
    consulta.Refresh
    
    With consulta.Recordset
        If .RecordCount = 1 Then
            Cod_Operador_Caixa = !operadorcx
            Cod_Controle_Caixa = !controleCx
            Cod_Objeto_Caixa = !Codigo
        Else
            MsgBox "Não existe este caixa cadastrado no sistema.", vbInformation, "Consulta de Caixa"
            Unload Me
        End If
    End With

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
    If naofaz <> "S" Then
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
    Else
        naofaz = "S"
    End If
End If
Exit Sub
sshsh:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ssj

    naofaz = ""
    vFormulario = ""
    vNomeCliente = ""
    vCodigoControle = 0


Exit Sub
ssj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ssj


    If KeyCode = vbKeyBack Then
       codpg.SetFocus
       Exit Sub
    End If

    Atalhos KeyCode, Shift

    If KeyCode = 13 Then
        
            With data5.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                    .Find ("codforma=" & data11.Recordset!Codigo)
                    If Not .EOF Then
                        MsgBox "Esta forma de pagamento ja foi utilizada. Favor selecionar outra", vbInformation
                        Exit Sub
                    End If
                End If
             End With
             
            dPrimeiroVencimento = CDate("01/01/01")
            nParcelasAReceber = 0
            Dim nQtParcelasAutomatica As Integer
            nQtParcelasAutomatica = IIf(IsNull(data11.Recordset!juros), 1, data11.Recordset!juros)
            'If data11.Recordset!utilizacheque = "N" Then  ' UtilizaCheque - Controla o detalhamento de parcelas
               naofaz = "S"
               DetalheForma.vFormulario = Me.name
               DetalheForma.nQTParcelaAuto = nQtParcelasAutomatica
               DetalheForma.vTipoPagamento = data11.Recordset!destino
               DetalheForma.Show 1
               If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
                  Exit Sub
               End If
            'End If
            
            ntotalavista = 0
            With data5.Recordset 'data5 -> pagtoorc
                If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                        ntotalavista = ntotalavista + IIf(IsNull(!valor), 0, !valor)
                        .MoveNext
                    Wend
                End If
            End With
            With data5.Recordset 'Adciona no pagtoorc
                
                .AddNew
                !Idunico = GerarNovoCodigoTabela(data5.ConnectionString, "pagtoorc")
                !Codigo = Cod_Orcamento
                !CodForma = data11.Recordset!Codigo 'data11 -> TiposdePagamentos
                !Forma = data11.Recordset!GRUPOFORMA
                !loja = Form1.lojaAtual.Recordset!Codigo
                !GRUPOFORMA = data11.Recordset!descricao
                !TEF = data11.Recordset!TEF
                !idforma = data11.Recordset!ChaveUnica
                !valor = vValorPG
                !datafat = vDataPG
                !parcelas = nParcelasAReceber
                !destino = data11.Recordset!destino
                !Cartao = data11.Recordset!Cartao
                !avista = data11.Recordset!avista
                !letra = data11.Recordset!letra
                !geradorparcelas = data11.Recordset!utilizacheque
                data5.Recordset.Update
                data5.Recordset.MoveLast
                
                nIdUnicoPgto = !Idunico
                cTipoDoc = data11.Recordset!tipodoc
                cDestino = data11.Recordset!destino
                nCartao = data11.Recordset!Cartao
                cAvista = data11.Recordset!avista
            
            End With
            data5.Recordset.Update
            
            If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
                data5.Recordset.MoveLast
            End If
            
            data5.Recordset!Forma = data11.Recordset!GRUPOFORMA
            data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
            data5.Recordset!dias = 0
            data5.Recordset!datafat = vDataPG
            cControle = data5.Recordset.Fields("idunico").Value
            data5.Recordset!controle = cControle
            data5.Recordset!valor = vValorPG - ntotalavista
            data5.Recordset.Update
            
            
            tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!idforma & "'"
            tabparcelas.Refresh
            
            nValorParcelado = vValorPG - ntotalavista
            
            If data7.Recordset.RecordCount > 0 Then 'data7 -> parcorc
                data7.Recordset.MoveLast
                nParc = data7.Recordset!parcela + 1
            Else
                nParc = 1
            End If
            nPrimeiro = 0
        
            If "N" = "N" Then
                 
                nParcelasAtual = 1
                nValorParcela = Round2(nValorParcelado / nParcelasAReceber, 2)
                nValorDiferenca = Round2(nValorParcelado - (nValorParcela * nParcelasAReceber), 2)
                While nParcelasAtual <= nParcelasAReceber
                    If nParcelasAtual = 1 Then
                        dDataVencimento = dPrimeiroVencimento
                    Else
                        dDataVencimento = DateAdd("M", nParcelasAtual - 1, dPrimeiroVencimento)
                    End If
                    
                    If nParcelasAReceber = nParcelasAtual Then
                       If nValorDiferenca < 0 Then
                          nValorParcela = nValorParcela - Abs(nValorDiferenca)
                       Else
                          nValorParcela = nValorParcela + nValorDiferenca
                       End If
                    End If
                    
                    If cDestino = "Cheques Recebidos" Then
                        Incluir_cheque Cod_Orcamento, nParc, emissao, dDataVencimento, nValorParcela, vNomeCliente, vNomeCliente, cCPF, cCPF, vCodCliente, cControle
                        naofaz = "S"
                    End If
                    Incluir_Parcorc Cod_Orcamento, nParc, dDataVencimento, nValorParcela, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
                    nParc = nParc + 1
                    nParcelasAtual = nParcelasAtual + 1
                Wend
                
            Else
                With tabparcelas.Recordset
                    If .RecordCount > 0 Then
                        .MoveFirst
                        While Not .EOF
                        nDias = Val(!dias)
                        nPerc = !Percentual
                        cTipo = "" ' Duplicata normal
                        If cDestino = "Cheques Recebidos" Then
                            'data4.RecordSource = "select * from clientes where codigo=" & vCodCliente
                            'data4.Refresh
                            'data4.Recordset.MoveFirst
                            cCPF = ""
                            Incluir_cheque Cod_Orcamento, nParc, emissao, DateAdd("d", Val(nDias), vDataPG), nValorParcelado * Val(nPerc) / 100, vNomeCliente, vNomeCliente, cCPF, cCPF, vCodCliente, cControle
                            naofaz = "S"
                        End If
                        Incluir_Parcorc Cod_Orcamento, nParc, DateAdd("d", Val(nDias), vDataPG), nValorParcelado * Val(nPerc) / 100, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
                        nParc = nParc + 1
                        .MoveNext
                        Wend
                    End If
                End With
            End If
        
            If cDestino = "Cheques Recebidos" Then
               naofaz = "S"
               ChequesOrc.vFormulario = "FormasPG"
               ChequesOrc.Show 1
               naofaz = "S"
            End If
        
            If KeyCode = 13 Then
                With data5.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       nvlinf = 0
                       While Not .EOF
                            nvlinf = nvlinf + !valor
                            .MoveNext
                       Wend
                       vlinformado = nvlinf
                       vlAreceber = CCur(vValorPG) - nvlinf
                    End If
                    .MoveFirst
                End With
            End If
            
            With data5.Recordset
                 If .RecordCount > 0 Then
                    .MoveLast
                 End If
            End With
            
            dbgrid3.SetFocus
            SendKeys "{right}" + "{right}" + "{end}" + "{up}"
    
    End If

Exit Sub
ssj:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Command2_Click()
On Error GoTo sjksjkd
    
    If data5.Recordset.AbsolutePosition > 0 Then
        With data7.Recordset
             .MoveFirst
             While Not .EOF
                If !controle = data5.Recordset!controle Then
                   If data7.Recordset!destino = "Cheques Recebidos" Then
                     ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Cod_Orcamento & "'"
                     ChequesOrc.datPrimaryRs.Refresh
                     If ChequesOrc.datPrimaryRs.Recordset.RecordCount > 0 Then
                        ChequesOrc.datPrimaryRs.Recordset.MoveFirst
                        While Not ChequesOrc.datPrimaryRs.Recordset.EOF
                              ChequesOrc.datPrimaryRs.Recordset.Delete
                              ChequesOrc.datPrimaryRs.Recordset.MoveNext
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
        End With
        
        If data5.Recordset.RecordCount = 1 Then
           data5.Recordset.MoveFirst
        End If
        
        data5.Recordset.Delete
        If data5.Recordset.RecordCount > 0 Then
            data5.Recordset.MoveFirst
        End If
    
    End If
Exit Sub
sjksjkd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox3_Change()
On Error GoTo Erro
    MaskEdBox3.Mask = "99/99/99"
    MaskEdBox3.SelStart = 0
    MaskEdBox3.SelLength = Len(MaskEdBox3)
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
On Error GoTo sksjskd
If KeyAscii = 13 Then
   If Not IsDate(MaskEdBox3) Then
       MsgBox "Data inválida", vbInformation, "Vencimento de Parcela"
       MaskEdBox3.Mask = ""
       MaskEdBox3 = ""
       MaskEdBox3.Mask = "99/99/99"
       MaskEdBox3.SelStart = 0
       MaskEdBox3.SelLength = Len(MaskEdBox3)
       Exit Sub
   End If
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
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox3_LostFocus()
On Error GoTo Erro
    MaskEdBox3.Mask = ""
    MaskEdBox3 = ""
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid3_dblClick()
On Error GoTo Erro
            If data5.Recordset.AbsolutePosition > 0 Then
               If data5.Recordset!destino = "Cheques Recebidos" Then
                  ChequesOrc.vFormulario = "FormasPG"
                  ChequesOrc.Show 1
                  naofaz = "S"
               End If
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid3_KeyPress(KeyAscii As Integer)
On Error GoTo msgErroGrades
    If KeyAscii = 13 Then
        If dbgrid3.Col < 3 Then
           SendKeys "{right}"
        Else
           naofaz = "S"
           dbgrid3.SetFocus
           codpg.Text = ""
           codpg.SetFocus
           codpg.SelLength = Len(codpg)
        End If
    End If
            
    If KeyAscii = 13 And dbgrid3.Col = 3 Then
               
        ntotalavista = 0
        data5.Recordset.Update
         
        'If data5.Recordset.RecordCount > 0 Then
        '   data5.Recordset.MoveLast
        'End If
        'data7.RecordSource = "select * from parcorc where idunico IS NULL"
        'data7.Refresh
        
        If data5.Recordset.AbsolutePosition + 1 > 0 Then
           nDias = data5.Recordset!dias
        Else
           nDias = 0
        End If
        If data5.Recordset.AbsolutePosition + 1 = 0 Or data5.Recordset.RecordCount = 0 Then
           Exit Sub
        End If
               
        If data7.Recordset.RecordCount > 0 Then
           data7.Recordset.MoveFirst
           data7.Recordset.Find ("CONTROLE=" & data5.Recordset!controle)
           If data7.Recordset.EOF Then
              data7.Recordset.MoveLast
              nParc = data7.Recordset!parcela + 1
           Else
              nParc = data7.Recordset!parcela '1
           End If
        Else
           nParc = 1
        End If
                
        If "N" = "S" Then
            tabparcelas.RecordSource = "Select * from TabparcPagto where codigo=" & data5.Recordset!idforma
            tabparcelas.Refresh
            While Not tabparcelas.Recordset.EOF
                With data7.Recordset
                      data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                      cTipoDoc = !tipodoc
                      cTipo = !TIPO
                      cDestino = !destino
                      cCartao = !Cartao
                      cAvista = !avista
                      data7.Recordset.MoveFirst
                      nValorParcelado = data5.Recordset!valor
                      nDias = Val(tabparcelas.Recordset!dias)
                      If nDias = 0 Then
                         nDias = data5.Recordset!dias
                      End If
                      nPerc = tabparcelas.Recordset!Percentual
                      data7.Recordset.Find ("parcela=" & nParc)
                      Alterar_Parcorc Cod_Orcamento, nParc, DateAdd("d", Val(nDias), vDataPG), nValorParcelado * Val(nPerc) / 100, data5.Recordset!controle, cTipo, cTipoDoc, cDestino, cCartao, cAvista
                      nParc = nParc + 1
                      data7.Recordset.Update
                      data7.Recordset.MoveNext
                End With
                tabparcelas.Recordset.MoveNext
            Wend
       Else ' sem o gerador de parcelas
             nValorASerParcelado = data5.Recordset!valor
             nParcelasItem = IIf(data5.Recordset!parcelas = 0, 1, data5.Recordset!parcelas)
             nValorParcela = Round2(nValorASerParcelado / nParcelasItem, 2)
             nDiferencavalor = nValorASerParcelado - (nValorParcela * nParcelasItem)
             With data7.Recordset
                  .Find ("controle='" & data5.Recordset!controle & "'")
                  nContadorParcelas = 0
                   While Not .EOF
                          If !controle = data5.Recordset!controle Then
                             nContadorParcelas = nContadorParcelas + 1
                          End If
                          If nContadorParcelas = nParcelasItem Then
                             If nDiferencavalor > 0 Then
                                nValorParcela = nValorParcela - nDiferencavalor
                             Else
                                nValorParcela = nValorParcela + nDiferencavalor
                             End If
                          End If
                          !valor = nValorParcela
                          .Update
                          .MoveNext
                   Wend
             End With
       End If
       With data5.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               nvlinf = 0
               While Not .EOF
                    nvlinf = nvlinf + !valor
                    .MoveNext
               Wend
               vlinformado = nvlinf
               vlAreceber = CCur(vValorPG) - nvlinf
            End If
            .MoveLast
       End With
    
    End If
    
    If KeyCode = 13 And Val(vlinformado) > Val(vlAreceber) Then
        dbgrid3.SetFocus
        grdDataGrid.SetFocus
        Exit Sub
    End If
    
    SendKeys "{end}"

Exit Sub
msgErroGrades:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
Else
   MsgBox Err.Description
   Resume Next
End If
End Sub


Private Sub Command5_Click()
On Error GoTo DKDFJK
    
    If data7.Recordset.RecordCount > 0 Then
        data7.Recordset.MoveFirst
        MaskEdBox3.SetFocus
        Exit Sub
    End If

Exit Sub
DKDFJK:
MsgBox Err.Description
Resume Next

End Sub

Private Sub DBGrid2_OnAddNew()
On Error GoTo Erro

 data7.Recordset!Codigo = lbCodigo.Caption

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCaixas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        codpg.SetFocus
    End If
End Sub

Private Sub cbCaixas_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then grdDataGrid.SetFocus
    Atalhos KeyCode, Shift
    If KeyCode <> vbKeyUp Or KeyCode <> vbKeyDown Then
        KeyCode = 0
    End If
    
End Sub


Function Efetiva_Cartao_RecebimentoCrediario(cControleCX As String, cDocumento As String, cNomeCliente As String, nLoja As Integer) As Boolean

On Error GoTo Erro
Dim tmp_recordset As ADODB.Recordset
Dim nCodigoVenda As Double
Dim nTotalParcelas As Integer
Dim nPerc As Currency
Dim interv As Integer
Dim nParcela As Integer
Dim dDiaVencimento As Date
Dim nParcelaNominal As Currency

 

With Me
        .Cartoes.Refresh
        
        Set tmp_recordset = cnConexaoUniversal.Execute("select max(codigovenda) as expr1 from vendascartao with (nolock)")
    
        tmp_recordset.MoveFirst
        If IsNull(tmp_recordset!EXPR1) Then
            nCodigoVenda = 1
        Else
            nCodigoVenda = tmp_recordset!EXPR1 + 1
        End If
         
         
        If .Cartoes.Recordset.RecordCount > 0 Then
            .Cartoes.Recordset.MoveFirst
            If IsNull(.data5.Recordset!Cartao) = False Or .data5.Recordset!Cartao > 0 Then
                .Cartoes.Recordset.Find ("codigocartao=" & .data5.Recordset!Cartao)
            Else
                MsgBox "Erro no cadastro na forma de pagamento < " & UCase(descricao) & " >." & vbCrLf & _
                "Não foi definida a operadora de cartão de crédito.", vbInformation, "DinnamuS"
                Exit Function
            End If
            If .Cartoes.Recordset.EOF Then
                Exit Function
            Else
                If .data5.Recordset!avista = "S" Then
                   nPerc = .Cartoes.Recordset!PercAvista
                Else
                   nPerc = .Cartoes.Recordset!PercAprazo
                End If
                perc = nPerc
                interv = .Cartoes.Recordset!intervalo
                nTotalParcelas = 0
                If .data7.Recordset.RecordCount > 0 Then
                   .data7.Recordset.MoveFirst
                   While Not .data7.Recordset.EOF
                         If .data7.Recordset!destino = "Cartao de Credito" And .data7.Recordset!controle = .data5.Recordset!controle Then
                            nTotalParcelas = nTotalParcelas + 1
                         End If
                         .data7.Recordset.MoveNext
                   Wend
                End If
                
                
                If Not Atendimento_RegistraCartaoDeCredito(nCodigoVenda, cDocumento, date, .Cartoes.Recordset!nome, _
                                                    .data5.Recordset!Cartao, Replace(CStr(nTotalParcelas), ",", "."), Replace(CStr(.data5.Recordset!valor), ",", "."), _
                                                    IIf(.data5.Recordset!avista = "S", 1, 0), interv, nPerc, _
                                                     cNomeCliente, _
                                                    nLoja) Then
                    Exit Function
                End If
                 
                If .data5.Recordset!avista = "S" Then
                   nPerc = .Cartoes.Recordset!PercAvista
                Else
                   nPerc = .Cartoes.Recordset!PercAprazo
                End If
                perc = nPerc
                interv = .Cartoes.Recordset!intervalo
                nTotPar = nTotalParcelas
                nParcela = 1
                nParcelaNominal = CCur(.data5.Recordset!valor) / nTotPar
                dDataBase = date
                nDiasInt = .Cartoes.Recordset!intervalo
                
                .data7.Recordset.MoveFirst
                .dtParcelas.Refresh
                While Not .data7.Recordset.EOF
                    If .data7.Recordset!controle = .data5.Recordset!controle Then
                        dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                        DiaUtil = "N"
                        ESabado = "N"
                        EDomingo = "N"
                        EFeriado = "N"
                        While DiaUtil = "N"
                            .feriados.RecordSource = "select * from feriado where diaferiado=" & Format(dDiaVencimento, "mm/dd/yy")
                            .feriados.Refresh
                            If .feriados.Recordset.RecordCount > 0 Then
                                .feriados.Recordset.MoveFirst
                            End If
                            If .feriados.Recordset.RecordCount > 0 Then
                                EFeriado = "S"
                                dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                            Else
                                EFeriado = "N"
                            End If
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
                        If Not Atendimento_ParcelaCartaoDeCredito(nCodigoVenda, nParcela, dDiaVencimento, nParcelaNominal, _
                                                            Round2(nParcelaNominal - nParcelaNominal * Val(nPerc) / 100, 2)) Then
                           Exit Function
                        End If
                         
                        nDiasInt = nDiasInt + .Cartoes.Recordset!intervalo
                        nParcela = nParcela + 1
                    End If
                    .data7.Recordset.MoveNext
                Wend
            End If
        End If

End With

Efetiva_Cartao_RecebimentoCrediario = True

Exit Function
Erro:
 
MsgBox "Não foi possivel efetivar as parcelas do cartão." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
 
 
End Function


Function CapturarDataPagto() As Collection
On Error GoTo skdjskj

Set cvDataPagtoDuplicata = New Metodos_Aux.CapturaValores

cvDataPagtoDuplicata.Iniciar "Data Pagto da Parcela(s)", Me.Top, Me.Left

cvDataPagtoDuplicata.AddCampo "Data :", "99/99/99", "dd/mm/yy", date, eData

Set CapturarDataPagto = cvDataPagtoDuplicata.Exibir()


Exit Function
skdjskj:
MsgBox Err.Description
End Function
