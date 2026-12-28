VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form DebitoCliente 
   BackColor       =   &H00000000&
   Caption         =   "Lançamento de Débitos"
   ClientHeight    =   5610
   ClientLeft      =   60
   ClientTop       =   3210
   ClientWidth     =   11805
   Icon            =   "DebitoCliente.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   11805
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "DebitoCliente.frx":0442
      Height          =   2460
      Left            =   4380
      TabIndex        =   1
      Top             =   780
      Visible         =   0   'False
      Width           =   5475
      _ExtentX        =   9657
      _ExtentY        =   4339
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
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
   Begin VB.CommandButton Command1 
      Caption         =   "&Lançar Débito"
      Height          =   870
      Left            =   7395
      Picture         =   "DebitoCliente.frx":0456
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   3675
      Width           =   1395
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Fechar"
      Height          =   870
      Left            =   10320
      Picture         =   "DebitoCliente.frx":0898
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4680
      Width           =   1395
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Re-&Imprimir"
      Height          =   870
      Left            =   8850
      Picture         =   "DebitoCliente.frx":0CDA
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3675
      Width           =   1395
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
      Left            =   11010
      TabIndex        =   9
      Top             =   990
      Width           =   675
   End
   Begin VB.CommandButton Command2 
      Height          =   315
      Left            =   6960
      Picture         =   "DebitoCliente.frx":111C
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1020
      Width           =   345
   End
   Begin VB.CommandButton Command5 
      Height          =   345
      Left            =   6930
      Picture         =   "DebitoCliente.frx":121E
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2865
      Width           =   360
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "DebitoCliente.frx":1320
      Height          =   2520
      Left            =   7425
      TabIndex        =   0
      Top             =   990
      Width           =   4260
      _ExtentX        =   7514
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
      Caption         =   "Escolha o Tipo de Debito"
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
            ColumnWidth     =   2805,166
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox MaskEdBox3 
      DataField       =   "data"
      DataSource      =   "data7"
      Height          =   300
      Left            =   1965
      TabIndex        =   2
      Top             =   3195
      Width           =   1485
      _ExtentX        =   2619
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "DebitoCliente.frx":1335
      Height          =   2145
      Left            =   165
      TabIndex        =   3
      Top             =   3195
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   3784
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
      ColumnCount     =   4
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
      BeginProperty Column03 
         DataField       =   "doc"
         Caption         =   "Doc.Gerado"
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
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2085,166
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1950,236
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid3 
      Bindings        =   "DebitoCliente.frx":1349
      Height          =   1275
      Left            =   180
      TabIndex        =   4
      Top             =   1335
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   2249
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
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
   Begin MSAdodcLib.Adodc data4 
      Height          =   330
      Left            =   2535
      Top             =   2010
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
   Begin MSAdodcLib.Adodc data7 
      Height          =   345
      Left            =   1920
      Top             =   1815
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
      RecordSource    =   "select * from parcLD where codigo is null"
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
      Height          =   345
      Left            =   2490
      Top             =   2145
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
      RecordSource    =   "select * from pgtoLD where codigo is null"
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
      Left            =   315
      Top             =   1605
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
      RecordSource    =   "select * from [TiposdePagamentos]"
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
      Left            =   2835
      Top             =   2100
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   345
      Left            =   1035
      Top             =   1665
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   570
      Top             =   1965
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
      RecordSource    =   "select * from dadosLD where idunico=null"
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
   Begin VB.TextBox refaz 
      Alignment       =   2  'Center
      Height          =   450
      Left            =   7830
      TabIndex        =   10
      Text            =   "S"
      Top             =   1575
      Width           =   750
   End
   Begin MSAdodcLib.Adodc baixarec 
      Height          =   360
      Left            =   525
      Top             =   1770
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
   Begin MSAdodcLib.Adodc data6 
      Height          =   360
      Left            =   1560
      Top             =   4110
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
   Begin MSAdodcLib.Adodc cheques 
      Height          =   360
      Left            =   2310
      Top             =   3690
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
      Left            =   3675
      Top             =   3375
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
      Left            =   3120
      Top             =   3975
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
      Left            =   2940
      Top             =   3735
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
      Left            =   3195
      Top             =   3225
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
   Begin Crystal.CrystalReport carne 
      Left            =   9120
      Top             =   1650
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "carned.rpt"
      Destination     =   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
   End
   Begin MSComDlg.CommonDialog IMPRESSORA 
      Left            =   9945
      Top             =   1395
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Impressão do Carne"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Height          =   840
      Left            =   90
      TabIndex        =   13
      Top             =   75
      Width           =   11655
      Begin VB.TextBox txtFields 
         DataField       =   "codvendedor"
         DataSource      =   "datPrimaryRS"
         Height          =   330
         Index           =   3
         Left            =   1155
         TabIndex        =   20
         Top             =   300
         Width           =   660
      End
      Begin VB.TextBox dbcombo1 
         DataField       =   "nome"
         DataSource      =   "datPrimaryRS"
         Height          =   330
         Left            =   4980
         TabIndex        =   15
         Top             =   330
         Width           =   4410
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codcliente"
         DataSource      =   "datPrimaryRS"
         Height          =   330
         Index           =   2
         Left            =   4290
         TabIndex        =   14
         Top             =   330
         Width           =   660
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryrs"
         Height          =   330
         Left            =   10110
         TabIndex        =   16
         Top             =   315
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dbcombo3 
         Bindings        =   "DebitoCliente.frx":135D
         DataField       =   "vendedor"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   1830
         TabIndex        =   19
         Top             =   315
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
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
      Begin VB.Label lblLabels 
         BackStyle       =   0  'Transparent
         Caption         =   "Operador"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Index           =   4
         Left            =   105
         TabIndex        =   21
         Top             =   330
         Width           =   1125
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   3525
         TabIndex        =   18
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   9510
         TabIndex        =   17
         Top             =   360
         Width           =   1455
      End
   End
   Begin MSAdodcLib.Adodc data3 
      Height          =   330
      Left            =   1350
      Top             =   1920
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
   Begin MSAdodcLib.Adodc feriados 
      Height          =   345
      Left            =   2670
      Top             =   3900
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
   Begin VB.CommandButton Command4 
      Caption         =   "&Apagar"
      Height          =   870
      Left            =   10320
      Picture         =   "DebitoCliente.frx":1371
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   3675
      Width           =   1395
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H80000012&
      Caption         =   "Forma de Pagamento"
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
      Left            =   180
      TabIndex        =   6
      Top             =   1035
      Width           =   7125
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H80000007&
      Caption         =   "Descrição das Parcelas"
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
      Left            =   150
      TabIndex        =   5
      Top             =   2865
      Width           =   7140
   End
End
Attribute VB_Name = "DebitoCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Sub GeraCartao()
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
                                  data7.Recordset!doc = datPrimaryRs.Recordset!IDUNICO & "D"
                                  data7.Recordset.Update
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
                         !doc = Trim(Str(datPrimaryRs.Recordset!IDUNICO)) & "D"
                         !emissao = Date
                         !nomecartao = Cartoes.Recordset!nome
                         !codigocartao = data5.Recordset!Cartao
                         !NumerodeParcelas = nTotalParcelas
                         !valornominal = data5.Recordset!valor
                         !avista = IIf(data5.Recordset!avista = "S", True, False)
                         !intervalo = interv
                         !percentual = nPerc
                         !NomeCliente = dbcombo1
                         !LOJA = 1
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
                    nParcelaNominal = CCur(data5.Recordset!valor) / nTotPar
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
                                       
                                           feriados.RecordSource = "select * from feriado where diaferiado='" & Format(dDiaVencimento, "mm/dd/yyyy") & "'"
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
End Sub

Private Sub Command1_Click()

On Error GoTo UpdateErr:


   If data5.Recordset.RecordCount = 0 Then
      MsgBox "É necessário informar uma forma de pagamento", vbYesNo, "Venda"
      Exit Sub
   End If
   ctiponota = "O"
   datPrimaryRs.Recordset!feito = "S"

   datPrimaryRs.Recordset!totalbruto = totalmov
   datPrimaryRs.Recordset.Update
   cNomeCli = dbcombo1

   If MsgBox("Deseja imprimir o comprovante da operação efetuada ?", vbYesNo, "Lançar Debito") = vbYes Then
      nRet = ImprimeOrcamentoModoTexto(1)
   End If
   
      
   
  
 
  With Form1.lojaAtual.Recordset
      
        nJuros = IIf(IsNull(!juros), 0, !juros)
        nIncidencia = IIf(IsNull(!incidencia), 0, !incidencia)
        nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
  End With


 
  With datPrimaryRs.Recordset
       data5.Recordset.MoveFirst
       While Not data5.Recordset.EOF
                If data5.Recordset!Destino = "A Receber & Crediario" Then
                    
                   'nTotalParcela = data7.Recordset.RecordCount
                    
                   
                   'data7.Refresh
                   
                   DATA8.Refresh
                   data7.Recordset.MoveFirst
                   While Not data7.Recordset.EOF
                         If data7.Recordset!controle = data5.Recordset!controle Then
                            data7.Recordset!doc = datPrimaryRs.Recordset!IDUNICO & "D"
                            data7.Recordset.Update
                            DATA8.Recordset.AddNew
                            DATA8.Recordset!TITULO = datPrimaryRs.Recordset!IDUNICO & "D"
                            DATA8.Recordset!digito = data7.Recordset!parcela
                            DATA8.Recordset!codcliente = txtFields(2)
                            DATA8.Recordset!nome = dbcombo1
                            DATA8.Recordset!codforma = data5.Recordset!codforma
                            DATA8.Recordset!forma = data5.Recordset!forma
                            DATA8.Recordset!valor = data7.Recordset!valor
                            DATA8.Recordset!valorrestante = data7.Recordset!valor
                            DATA8.Recordset!emissao = Date
                            DATA8.Recordset!vencimento = data7.Recordset!Data
                            DATA8.Recordset!dataresto = data7.Recordset!Data
                            DATA8.Recordset!tipojuros = nTipo
                            DATA8.Recordset!incidencia = nIncidencia
                            DATA8.Recordset!juros = nJuros
                            DATA8.Recordset!Situacao = "N"
                            DATA8.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                            DATA8.Recordset.Update
                            
                            baixarec.Refresh
                            baixarec.Recordset.AddNew
                            baixarec.Recordset!Codigo = DATA8.Recordset!Codigo
                            baixarec.Recordset.Update
                            
                            'data7.Recordset.MoveNext
                          End If
                          data7.Recordset.MoveNext
                    Wend
                    If MsgBox("Deseja imprimir o Carnê ?", vbYesNo, "Lançar Debito") = vbYes Then
                       ImprimeCarne
                    End If
                    

                ElseIf data5.Recordset!Destino = "Cartao de Credito" Then
                              
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Doc Nº " & datPrimaryRs.Recordset!IDUNICO
                                    !TIPO = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !inicio = "P"
                                    !Data = Date
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !valor = data5.Recordset!valor
                                    !CODIGOORC = datPrimaryRs.Recordset!IDUNICO & "D"
                                    .Update
                                End With
                       GeraCartao
                ElseIf data5.Recordset!Destino = "Cheques Recebidos" Then

                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Doc Nº " & datPrimaryRs.Recordset!IDUNICO
                                    !TIPO = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !Data = Date
                                    !inicio = "P"
                                    !valor = data5.Recordset!valor
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !CODIGOORC = datPrimaryRs.Recordset!IDUNICO & "D"
                                    .Update
                                End With
                            
                            
                               cheques.Refresh
                               historico.Refresh
                               data7.Recordset!doc = datPrimaryRs.Recordset!IDUNICO & "D"
                               data7.Recordset.Update
                               With cheques.Recordset
                                    ChequesLD.datPrimaryRs.RecordSource = "select * from chequesLD where orc='" & datPrimaryRs.Recordset!IDUNICO & "' and controle ='" & data5.Recordset!controle & "'"
                                    ChequesLD.datPrimaryRs.Refresh
                                    data7.Recordset.MoveFirst
                                    While Not data7.Recordset.EOF
                                         If data7.Recordset!controle = data5.Recordset!controle Then
                                            .AddNew
                                            !numero = datPrimaryRs.Recordset!IDUNICO & "D"
                                            !orc = ChequesLD.datPrimaryRs.Recordset!orc
                                            !parcela = ChequesLD.datPrimaryRs.Recordset!parcela
                                            !depositar = data7.Recordset!Data
                                            !emissao = Date
                                            !valor = data7.Recordset!valor
                                            !Banco = ChequesLD.datPrimaryRs.Recordset!Banco
                                            !conta = ChequesLD.datPrimaryRs.Recordset!conta
                                            !agencia1 = ChequesLD.datPrimaryRs.Recordset!agencia1
                                            !numerocheque = ChequesLD.datPrimaryRs.Recordset!numerocheque
                                            !CODSITUACAO = "0"
                                            !Situacao = "A DEPOSITAR"
                                            !DATAMOV = data7.Recordset!Data
                                            
                                            !codcliente = txtFields(2)
                                            '!titular = ChequesOrc.datPrimaryRs.Recordset!titular
                                            !CPFCLIENTE = ChequesLD.datPrimaryRs.Recordset!CPFCLIENTE
                                            !NomeCliente = dbcombo1
                                            cheques.Recordset.Update
                                            nChaveCheque = !chaveid
                                            With historico.Recordset
                                                .AddNew
                                                !Num = nChaveCheque
                                                !codsituacao1 = "0"
                                                !nomesituacao = "A Depositar"
                                                !Data = data7.Recordset!Data
                                                !valor = ChequesLD.datPrimaryRs.Recordset!valor
                                                .Update
                                            End With
                                            ChequesLD.datPrimaryRs.Recordset.MoveNext
                                        End If
                                        data7.Recordset.MoveNext
                                   Wend
                                End With
                                
                ElseIf data5.Recordset!Destino = "Caixa" Then
                       data7.Recordset.MoveFirst
                       While Not data7.Recordset.EOF
                             If data7.Recordset!Data = Date Then
                                nValor = data7.Recordset!valor
                                data6.Refresh

                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Debito Nº " & datPrimaryRs.Recordset!IDUNICO & "D"
                                    !TIPO = "Entrada"
                                    !inicio = "P"
                                    !conta = data5.Recordset!forma
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !Data = data7.Recordset!Data
                                    !valor = nValor
                                    !CODIGOORC = datPrimaryRs.Recordset!IDUNICO & "D"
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
          'Efetuar movimentação de estoque
          
  End With

dbcombo1 = cNomeCli

datPrimaryRs.Recordset.Update

Form_Activate
  
  



  Exit Sub
UpdateErr:
  MsgBox Err.Description

End Sub



Private Sub Command10_Click()
On Error GoTo sajdash
nRet = InputBox("Informe o numero do Documento :", "Reimprimir Debito")


If Len(Trim(nRet)) > 0 Then
   datPrimaryRs.Refresh
   nCodigoNovo = Val(Left(nRet, Len(Trim(nRet)) - 1))
   datPrimaryRs.RecordSource = "select * from dadosLD where idunico=" & nCodigoNovo
   datPrimaryRs.Refresh
   If datPrimaryRs.Recordset.RecordCount > 0 Then
      data5.RecordSource = "select * from pgtoLD where codigo =" & nCodigoNovo
      data5.Refresh
      data7.RecordSource = "select * from parcLD where codigo = " & nCodigoNovo
      data7.Refresh
      If MsgBox("Deseja Imprimir o Comprovante ?", vbYesNo) = vbYes Then
         ImprimeOrcamentoModoTexto (1)
      End If
      If MsgBox("Deseja Imprimir o Carne ?", vbYesNo) = vbYes Then
         ImprimeCarne
      End If
    Else
       MsgBox "Documento não encontrado", vbInformation
    End If
    Form_Activate
End If



Exit Sub
sajdash:
MsgBox Err.Description
End Sub

Private Sub Command3_Click()
Unload Me
End Sub

Private Sub Command4_Click()
On Error GoTo fkfjd


        If MsgBox("Deseja cancelar as informações digitadas", vbYesNo, "Lançar Debito") = vbYes Then
           datPrimaryRs.Refresh
           datPrimaryRs.Recordset.Delete
           Form_Activate
        End If
        
        
        Exit Sub
fkfjd:
        MsgBox Err.Description
End Sub

Private Sub Command6_Click()

End Sub

Private Sub dbcombo1_GotFocus()
dbcombo1.SelStart = 0
dbcombo1.SelLength = Len(dbcombo1)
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
                    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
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
                             nValorParcelado = data5.Recordset!valor
                             
                             nDias = Val(tabparcelas.Recordset!dias)
                             If nDias = 0 Then
                                nDias = data5.Recordset!dias
                             End If
                             nPerc = tabparcelas.Recordset!percentual
                             
                             !Codigo = data5.Recordset!Codigo
                             !parcela = nParc
                             
                             !Data = DateAdd("d", Val(nDias), Date)
                             
                             !valor = nValorParcelado * Val(nPerc) / 100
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
                            
                             ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
                          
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
                       data5.Recordset!valor = totalmov - ntotalavista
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
                                            
                                            
                                            !Codigo = data5.Recordset!Codigo
                                            !parcela = nParc
                                            !Data = DateAdd("d", Val(nDias), Date)
                                            !valor = nValorParcelado * Val(nPerc) / 100
                                            !controle = data5.Recordset!controle
                                            !TIPO = cTipo
                                            data7.Recordset.Update
                                        End With
                                     
                                     If cTipo = "CH" Then
                                           cFoiCheque = "S"
                                           ChequesLD.datPrimaryRs.Recordset.AddNew
                                           
                                           ChequesLD.datPrimaryRs.Recordset!orc = data5.Recordset!Codigo
                                           ChequesLD.datPrimaryRs.Recordset!parcela = nParc
                                           ChequesLD.datPrimaryRs.Recordset!depositar = DateAdd("d", Val(nDias), Date)
                                           ChequesLD.datPrimaryRs.Recordset!emissao = Date
                                           ChequesLD.datPrimaryRs.Recordset!valor = nValorParcelado * Val(nPerc) / 100
                                           ChequesLD.datPrimaryRs.Recordset.Update
                                        
                                         
                                     End If
                                     'End If
                                     .MoveNext
                                     nParc = nParc + 1
                               Wend
                               If cFoiCheque = "S" Then
                                  ChequesLD.Show 1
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
Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
          On Error GoTo errobusca
            If KeyAscii = 13 Then
               If dbcombo1 <> "** Consumidor **" And Len(dbcombo1) > 0 Then
                  If data4.Recordset.AbsolutePosition > 0 Then
                   
                     dbcombo1 = data4.Recordset!nome
                     
                     txtFields(2) = data4.Recordset!Codigo
                      SendKeys "{home}"
                  End If
               Else
                  MsgBox "Um débito so pode ser lançado ao INFORMAR O NOME DE UM CLIENTE", vbInformation, "Lançamento de Débitos"
                  dbcombo1.SetFocus
               End If
                
               
            End If
            Exit Sub
errobusca:
            MsgBox Err.Description
            
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errodbcombo1keyup
 
If Len(Trim(dbcombo1)) = 1 Then
   data4.Refresh
End If
If KeyCode = 13 Then
  If Len(Trim(txtFields(2))) > 0 And Val(txtFields(2)) <> 0 Then
   dbgrid4.Visible = False
   grdDataGrid.SetFocus
   Exit Sub
  Else
     dbcombo1.SetFocus
  End If
End If
            If KeyCode > 40 Then
               
               dbgrid4.Visible = True
               dbcombo1.SetFocus
               'With data4.Recordset
                  
                   data4.RecordSource = "select * from clientes where nome like '" & dbcombo1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & "ORDER BY NOME"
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

                     txtFields(2) = 0
                     dbcombo1 = "** Consumidor **"
                     
                     datPrimaryRs.Recordset.Update
                     dbgrid4.Visible = False
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     If Not IsNull(data4.Recordset!NASC) Then
                        If Day(Date) = Day(data4.Recordset!NASC) And Month(Date) = Month(data4.Recordset!NASC) Then
                           MsgBox "Feliz Aniversário !!!!!!!"
                           Beep
                           Beep
                           Beep
                        End If
                     End If
                     dbcombo1 = data4.Recordset!nome
                     txtFields(2) = data4.Recordset!Codigo
                     'MsgBox "TESTE"
                     dbgrid4.Visible = False
                     grdDataGrid.SetFocus
                     

                  End If

               End If
            End If
            If KeyCode = 27 Then
                dbgrid4.Visible = False
                dbcombo1.SetFocus
            End If
            Exit Sub
            
ErroGrid4_Keyup:
            MsgBox Err.Description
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
End Sub

Private Sub codpg_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjkdfkjdf
If KeyCode = 27 Then
    grdDataGrid.Visible = False
    DBGRID1.SetFocus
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
                          ChequesLD.datPrimaryRs.RecordSource = "select * from chequesLD where orc='" & datPrimaryRs.Recordset!IDUNICO & "'"
                          ChequesLD.datPrimaryRs.Refresh
                          If ChequesLD.datPrimaryRs.Recordset.RecordCount > 0 Then
                           
                             ChequesLD.datPrimaryRs.Recordset.MoveFirst
                             While Not ChequesLD.datPrimaryRs.Recordset.EOF
                                   ChequesLD.datPrimaryRs.Recordset.Delete
                                   ChequesLD.datPrimaryRs.Recordset.MoveNext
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
             
End Sub
Private Sub Command5_Click()
            If data7.Recordset.AbsolutePosition + 1 > 0 Then
                data7.Recordset.Delete
                data7.Recordset.MoveNext
             End If
End Sub

Private Sub Form_Activate()
On Error GoTo sksdjkdfj
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If



         If refaz = "S" Then
         
            With datPrimaryRs.Recordset
                 .AddNew
                 !Data = Date
                 !codcliente = 0
                 !nome = "** Consumidor **"
                 .Update
            End With
            
            'datPrimaryRs.Refresh
            nCodigoNovo = datPrimaryRs.Recordset!IDUNICO
            
            datPrimaryRs.Refresh
            datPrimaryRs.RecordSource = "select * from dadosLD where idunico=" & nCodigoNovo
            datPrimaryRs.Refresh
            
            data5.RecordSource = "select * from pgtoLD where codigo =" & nCodigoNovo
            data5.Refresh
            data7.RecordSource = "select * from parcLD where codigo = " & nCodigoNovo
            data7.Refresh
            data3.RecordSource = "select * from vendedor where loja=" & Form1.lojaAtual.Recordset!Codigo
            data3.Refresh
            data11.RecordSource = "select * from tiposdepagamentos where loja=" & Form1.lojaAtual.Recordset!Codigo & " AND (Bloqueado <> 1) OR (Bloqueado IS NULL)"
            data11.Refresh
            txtFields(3).SetFocus
     Else
         refaz = "S"
     End If
     Exit Sub
sksdjkdfj:
     MsgBox Err.Description
End Sub

Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ssj
If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If
If KeyCode = 13 Then
    refaz = "N"
    ValorDebito.Show 1
    totalmov = ValorDebito.vlrDebito
    MaskEdBox1 = Date
       ntotalavista = 0
                  
                    If data5.Recordset.RecordCount > 0 Then
                       data5.Recordset.MoveFirst
                    While Not data5.Recordset.EOF
                            
                             ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
                          
                          data5.Recordset.MoveNext
                    Wend
                    End If
            With data5.Recordset
                 .AddNew

                 
                 !Codigo = datPrimaryRs.Recordset!IDUNICO
                 !codforma = data11.Recordset!Codigo
                 
                 !forma = data11.Recordset!GRUPOFORMA
                 !GRUPOFORMA = data11.Recordset!descricao
                 !LOJA = Form1.lojaAtual.Recordset!Codigo
                 !valor = totalmov
                 !datafat = Date
                 !Destino = data11.Recordset!Destino
                 !Cartao = data11.Recordset!Cartao
                 !avista = data11.Recordset!avista
                 !idforma = data11.Recordset!chaveunica
                  data5.Recordset.Update
                 nIdUnicoPgto = !Codigo
                 
                 cTipoDoc = data11.Recordset!tipodoc
                 cDestino = data11.Recordset!Destino
                 nCartao = data11.Recordset!Cartao
                 cAvista = data11.Recordset!avista
                 
                 
                 
            End With
            
            '   With ConsPagamentos.datPrimaryRs.Recordset
                     data5.Recordset.Update
                    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
                        data5.Recordset.MoveLast
                    End If
                    
                    'If .EOF Then
                    '   MsgBox "Forma de pagamento não cadastrada", vbCritical, "Orçamento"
                    '    data5.Recordset!forma = " "
                    '    data5.Recordset!dias = 0
                    '    data5.Recordset.Update
                    'Else
                        data5.Recordset!forma = data11.Recordset!GRUPOFORMA
                        data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
                        data5.Recordset!dias = 0
                        data5.Recordset!datafat = Date
                       cControle = Mid(Time, 7, 2)
                        data5.Recordset!controle = cControle
                        data5.Recordset!valor = totalmov - ntotalavista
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
                            nTotalParcelas = .RecordCount
                            'nValorParcela
                            If .RecordCount > 0 Then
                               .MoveFirst
                                While Not .EOF
                                          nDias = Val(!dias)
                                          nPerc = !percentual
                                          cTipo = "" ' Duplicata normal
                                          
                                          If cDestino = "Cheques Recebidos" Then
                                             data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                                             data4.Refresh
                                             data4.Recordset.MoveFirst
                                             If Not IsNull(data4.Recordset!CPF) Then
                                                cCpf = data4.Recordset!CPF
                                             Else
                                                cCpf = ""
                                             End If
                                             refaz = "N"
                                             ChequesLD.datPrimaryRs.Recordset.AddNew
                                             ChequesLD.datPrimaryRs.Recordset!orc = datPrimaryRs.Recordset!IDUNICO
                                             ChequesLD.datPrimaryRs.Recordset!parcela = nParc
                                             ChequesLD.datPrimaryRs.Recordset!depositar = emissao
                                             ChequesLD.datPrimaryRs.Recordset!depositar = DateAdd("d", Val(nDias), MaskEdBox1)
                                             ChequesLD.datPrimaryRs.Recordset!valor = nValorParcelado * Val(nPerc) / 100
                                             ChequesLD.datPrimaryRs.Recordset!NomeCliente = dbcombo1
                                             ChequesLD.datPrimaryRs.Recordset!titular = dbcombo1
                                             ChequesLD.datPrimaryRs.Recordset!cpftitular = cCpf
                                             ChequesLD.datPrimaryRs.Recordset!CPFCLIENTE = cCpf
                                             ChequesLD.datPrimaryRs.Recordset!codcliente = txtFields(2)
                                             ChequesLD.datPrimaryRs.Recordset!controle = cControle
                                             ChequesLD.datPrimaryRs.Recordset.Update
                                                                                          naofaz = "N"
                                                                                          
                                          End If
                                          
                                          With data7.Recordset
                                            
                                               .AddNew
                                                !Codigo = nIdUnicoPgto
                                                !parcela = nParc
                                                
                                                'If nPrimeiro = 0 Then
                                                !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                                                'Else
                                                    
                                                 ' dDtaTemporaria = DateAdd("d", Val(nDias),  MaskEdBox1)
                                                 ' dDataFinal = CDate(nDiaInicial & "/" & Month(dDtaTemporaria) & "/" & Year(dDtaTemporaria))
                                                 ' !Data = dDataFinal
                                                  
                                                'End If
                                                'If nPrimeiro = 0 Then
                                                '   nDiaInicial = Day(DateAdd("d", Val(nDias),  MaskEdBox1))
                                                 '  nPrimeiro = 1
                                                'End If
                                                !valor = nValorParcelado * Val(nPerc) / 100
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
                                    refaz = "N"
                                    ChequesLD.Show 1
                                    refaz = "N"
                                 End If
                   'End If
            'End With

                    End If
               End With
          

 If KeyCode = 13 Then
   
End If

dbgrid3.SetFocus
SendKeys "{right}" + "{right}" + "{right}"

Exit Sub
End If
If KeyCode = 27 Then

 
dbcombo1.SetFocus
 
Exit Sub
End If

Exit Sub
ssj:
MsgBox Err.Description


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

End Sub

 

Private Sub MaskEdBox3_LostFocus()
MaskEdBox3.Mask = ""
End Sub
Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo errotxtfls
        If Index = 1 Then
                If Len(txtFields(1)) > 0 Then
                   Data2.Recordset.FindFirst ("sigla='" & txtFields(1) & "'")
                   If Data2.Recordset.NoMatch Then
                        
                      MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
                      txtFields(1).SetFocus
                   Else
                      dbcombo2 = Data2.Recordset!nome
                   End If
                End If
        End If
        If Index = 3 Then
                If Len(txtFields(3)) > 0 Then
                   data3.Recordset.MoveFirst
                   data3.Recordset.Find ("codigo='" & txtFields(3) & "'")
                   If data3.Recordset.EOF Then
                      MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
                      txtFields(3).SetFocus
                   Else
                      dbcombo3 = data3.Recordset!nome
                   End If
                End If
        End If
        If Index = 2 Then
              If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                 If Len(txtFields(2)) > 0 And txtFields(2) <> 0 Then
                    data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2)) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
                    data4.Refresh
                    dbgrid4.Visible = False
                    If data4.Recordset.RecordCount = 0 Then
                       MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                       txtFields(2).SetFocus
                    Else
                       dbcombo1 = data4.Recordset!nome
                       datPrimaryRs.Recordset.Update
                    End If
               End If
            End If
        End If
Exit Sub
errotxtfls:
MsgBox Err.Description
End Sub


Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eorkrk
        If KeyAscii = 13 Then
           If Index = 3 Then
              If Len(Trim(txtFields(3))) = 0 Then
                 Exit Sub
              End If
               txtFields(2).SetFocus
               txtFields(2).SelStart = 0
               txtFields(2).SelLength = Len(txtFields(2))
           ElseIf Index = 2 Then
                  If Trim(txtFields(2)) = "0" Or Len(Trim(txtFields(2))) = 0 Then
                     DescD = 0
                     DescC = 0
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     dbcombo1.SetFocus
                  End If
           End If
           
        End If
        Exit Sub
eorkrk:
        MsgBox Err.Description
End Sub

Private Sub ImprimeCarne()
On Error GoTo sakjdsa

            cImpressoraAtual = Printer.DriverName
            cPortaAtual = Printer.port
            


            IMPRESSORA.DialogTitle = "Impressão do Carne"
            IMPRESSORA.ShowPrinter
            
            ret = carne.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
            'carne.PrinterName = Printer.DriverName
            'carne.PrinterPort = Printer.port
            'carne.PrinterDriver = Printer.DriverName
            'Printer.PaperSize = "Personalizado"
            
            
           
            
            carne.SelectionFormula = "{parcLD.codigo}=" & datPrimaryRs.Recordset!IDUNICO
            carne.RetrieveDataFiles
            
            carne.Action = 1
            
            
            'Printer.de= cImpressoraAtual
            'Printer.Port = cPortaAtual
            'Printer.PaperSize = "Carta"
            


Exit Sub



sakjdsa:
MsgBox Err.Description


End Sub

Function ImprimeOrcamentoModoTexto(nCopias As Variant) As Integer
 On Error GoTo eorjkrj
         
         
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
        cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
       
            IMPRESSORA.ShowPrinter
            IMPRESSORA.DialogTitle = "Imprimir Carnê"
         
         'printer.Port=
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
          
        
         Printer.Print cNomeEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cEndeEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Fone: " & cFoneEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Doc Nº " & Trim(datPrimaryRs.Recordset!IDUNICO) & "D    " & Date & "   " & Time
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print txtFields(2) & " - " & dbcombo1
         Printer.CurrentY = Printer.CurrentY + 10
         If dbcombo1 <> "** Consumidor **" Then
            
            ' data4.Recordset.Find ("codigo='" & txtFields(0) & "'")
            data4.RecordSource = "select * from clientes where codigo=" & txtFields(2) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
            data4.Refresh
            data4.Recordset.MoveFirst
            Printer.Print "Endereço: " & data4.Recordset!Endereco
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print "Bairro: " & data4.Recordset!bairro & "    Cidade: " & data4.Recordset!Cidade & "   FONE:" & data4.Recordset!fone1
         End If
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Vendedor " & txtFields(3) & "  " & dbcombo3
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
       
         

         Printer.Print "Forma de Pagamento"
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         With data5.Recordset
              .MoveFirst
              While Not data5.Recordset.EOF
                   Printer.Print !codforma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                   .MoveNext
                   Printer.CurrentY = Printer.CurrentY + 10
              Wend
         End With
         Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         
               
         With data7.Recordset
              .MoveLast
              If .RecordCount >= 1 And !Data <> Date Then
                 .MoveFirst
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "Detalhes do Pagamento"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "------------------------------------------------"
                 
                 While Not .EOF
                       Printer.CurrentY = Printer.CurrentY + 10
                       Printer.Print !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                      .MoveNext
                 Wend
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "------------------------------------------------"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "RECONHECO E PAGAREI A QUANTIA ACIMA"
              End If
         End With
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         'If IsNull(datPrimaryrs.Recordset!ENTREGA) = False Then
         '   Printer.Print "End. de Entrega"
         '   Printer.CurrentY = Printer.CurrentY + 10
         '   Printer.Print datPrimaryrs.Recordset!ENTREGA
         '   Printer.CurrentY = Printer.CurrentY + 10
         'End If
       
         Printer.Print "------------------------------------------------"
         'Printer.Print Chr(14) & "GRATO. VOLTE SEMPRE !" & Chr(18)
         Printer.CurrentY = Printer.CurrentY + 10
         'Printer.Print "O ATENDIMENTO QUE CONQUISTA"
         'Printer.CurrentY = Printer.CurrentY + 10
         'Printer.Print "------------ EM VALOR FISCAL --------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.EndDoc
         
         Exit Function
eorjkrj:
         MsgBox Err.Description
         
         
         
End Function

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Cotação" Then
                 If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                  SendKeys "{left}"
                  DBGRID1.SetFocus
               Else
                  txtFields(2).SetFocus
                  txtFields(2).SelLength = Len(txtFields(2))
               End If
            End If
End Sub

 
Private Sub DBCombo3_LostFocus()
            
            If Len(dbcombo3) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("nome='" & dbcombo3 & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(3) = data3.Recordset!Codigo
               End If
            End If
           
End Sub
