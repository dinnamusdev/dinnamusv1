VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FormaPagtoCheckout 
   BackColor       =   &H00000000&
   BorderStyle     =   5  'Sizable ToolWindow
   ClientHeight    =   8655
   ClientLeft      =   4695
   ClientTop       =   450
   ClientWidth     =   7785
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "FpagtoCheckOut.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FpagtoCheckOut.frx":1E5A
   ScaleHeight     =   8655
   ScaleWidth      =   7785
   ShowInTaskbar   =   0   'False
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdExcluirForma 
      Caption         =   "(&Excluir)"
      Height          =   330
      Left            =   6885
      TabIndex        =   19
      Top             =   3915
      Width           =   705
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Efetivar Venda"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1330
      Left            =   6240
      Picture         =   "FpagtoCheckOut.frx":4DCE
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   7155
      Width           =   1185
   End
   Begin MSMask.MaskEdBox VALORVENDA 
      Height          =   645
      Left            =   4365
      TabIndex        =   2
      Top             =   870
      Width           =   3210
      _ExtentX        =   5662
      _ExtentY        =   1138
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   24.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.Frame Frame1 
      Height          =   60
      Left            =   -150
      TabIndex        =   0
      Top             =   720
      Width           =   7965
   End
   Begin MSMask.MaskEdBox DESCONTO 
      Height          =   645
      Left            =   4365
      TabIndex        =   11
      Top             =   1560
      Width           =   3210
      _ExtentX        =   5662
      _ExtentY        =   1138
      _Version        =   393216
      PromptInclude   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox TOTALVENDA 
      Height          =   840
      Left            =   3960
      TabIndex        =   5
      Top             =   2610
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   1482
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   30
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc data11 
      Height          =   345
      Left            =   4320
      Top             =   2925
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
   Begin MSMask.MaskEdBox MaskEdBox1 
      Height          =   630
      Left            =   2625
      TabIndex        =   9
      Top             =   7155
      Width           =   3105
      _ExtentX        =   5477
      _ExtentY        =   1111
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      Height          =   630
      Left            =   2625
      TabIndex        =   10
      Top             =   7830
      Width           =   3105
      _ExtentX        =   5477
      _ExtentY        =   1111
      _Version        =   393216
      BackColor       =   14810879
      PromptInclude   =   0   'False
      AutoTab         =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   " "
   End
   Begin MSDataGridLib.DataGrid dbgrid3 
      Bindings        =   "FpagtoCheckOut.frx":7B84
      Height          =   2490
      Left            =   3510
      TabIndex        =   14
      Top             =   4275
      Width           =   4050
      _ExtentX        =   7144
      _ExtentY        =   4392
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   12648447
      HeadLines       =   1
      RowHeight       =   17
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
         BeginProperty Column00 
            Locked          =   -1  'True
            ColumnWidth     =   480,189
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   1620,284
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   14,74
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1184,882
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "FpagtoCheckOut.frx":7B98
      Height          =   2490
      Left            =   345
      TabIndex        =   16
      Top             =   4275
      Width           =   3195
      _ExtentX        =   5636
      _ExtentY        =   4392
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12648447
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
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
      Caption         =   "Opções de Pagamento"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Codigo"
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
            ColumnWidth     =   450,142
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2115,213
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc data7 
      Height          =   345
      Left            =   4215
      Top             =   2955
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   345
      Left            =   5040
      Top             =   3000
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc dadosmov 
      Height          =   345
      Left            =   5400
      Top             =   2985
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc itensmoviestoque 
      Height          =   345
      Left            =   5565
      Top             =   2910
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc itensadevolver 
      Height          =   345
      Left            =   5280
      Top             =   2850
      Visible         =   0   'False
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
      RecordSource    =   "select * from itensdevolvidos where codigo is null"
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
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   345
      Left            =   4515
      Top             =   2820
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc dadoscartao 
      Height          =   345
      Left            =   4800
      Top             =   2850
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc dtparcelas 
      Height          =   345
      Left            =   4020
      Top             =   2865
      Visible         =   0   'False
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
      Left            =   4560
      Top             =   2880
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc cartaoes 
      Height          =   345
      Left            =   4080
      Top             =   3000
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc data6 
      Height          =   345
      Left            =   4530
      Top             =   2985
      Visible         =   0   'False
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
      RecordSource    =   "select * from caixa where codigo =null"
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
   Begin MSAdodcLib.Adodc cartoes 
      Height          =   345
      Left            =   4755
      Top             =   2805
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   345
      Left            =   4290
      Top             =   3000
      Visible         =   0   'False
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
      RecordSource    =   "select * from ARECEBER where CODIGO IS NULL"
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
   Begin MSAdodcLib.Adodc CHEQUES 
      Height          =   345
      Left            =   4365
      Top             =   2985
      Visible         =   0   'False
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
      RecordSource    =   "select * from CHEQUES where chaveid IS NULL"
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
   Begin MSAdodcLib.Adodc vendedor 
      Height          =   345
      Left            =   3960
      Top             =   2835
      Visible         =   0   'False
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
   Begin MSAdodcLib.Adodc adoBaixaRec 
      Height          =   345
      Left            =   4560
      Top             =   3000
      Visible         =   0   'False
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
      RecordSource    =   "select * from baixarec where codigo is null"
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
      Height          =   345
      Left            =   4680
      Top             =   2880
      Visible         =   0   'False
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
      RecordSource    =   "select * from baixarec where codigo is null"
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
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   5115
      Top             =   2790
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   345
      Left            =   4005
      Top             =   2895
      Visible         =   0   'False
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
   Begin VB.TextBox CODPG 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   345
      TabIndex        =   17
      Top             =   3890
      Width           =   3200
   End
   Begin MSAdodcLib.Adodc adoCaixas 
      Height          =   345
      Left            =   5280
      Top             =   2880
      Visible         =   0   'False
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
      RecordSource    =   "select * from caixas"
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
      Height          =   345
      Left            =   4800
      Top             =   3000
      Visible         =   0   'False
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
   Begin VB.TextBox txfoco 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   6720
      TabIndex        =   18
      Top             =   7560
      Width           =   255
   End
   Begin MSAdodcLib.Adodc data4 
      Height          =   345
      Left            =   3900
      Top             =   5010
      Visible         =   0   'False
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
      RecordSource    =   "select * from caixa where codigo =null"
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
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Forma de Pagamento"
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
      Height          =   375
      Left            =   3540
      TabIndex        =   15
      Top             =   3900
      Width           =   4035
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dinheiro"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   120
      TabIndex        =   13
      Top             =   7230
      Width           =   1965
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Troco"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   120
      TabIndex        =   12
      Top             =   7890
      Width           =   1335
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   39.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   930
      Left            =   345
      TabIndex        =   4
      Top             =   2565
      Width           =   2610
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Desconto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   23.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   345
      TabIndex        =   3
      Top             =   1605
      Width           =   2070
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor da Venda"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   23.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   345
      TabIndex        =   1
      Top             =   915
      Width           =   3345
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H80000012&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Left            =   0
      TabIndex        =   6
      Top             =   2400
      Width           =   7860
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Forma de Pagamento"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   690
      Left            =   840
      TabIndex        =   7
      Top             =   120
      Width           =   6015
   End
End
Attribute VB_Name = "FormaPagtoCheckout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public dPrimeiroVencimento As Date
Public nParcelasAReceber As Integer
Public bPodeLiberarVendaAcimaDoLimite As Boolean
Public bPodeLiberarVendaCredAtraso As Boolean
Public nCodigoClienteVendaLiberada As Integer
Public EntrandoEmVendaTEF  As Integer
Public RecarregarFormDeForma As Integer
Public ntotalvendaavista As Currency
Public nLiberadoDesconto As Currency

Private Sub cmdExcluirForma_Click()
On Error GoTo skdjk


ExcluirFormaPagamento


Exit Sub
skdjk:
MsgBox Err.Description


End Sub
Function ExcluirFormaPagamento() As Boolean
On Error GoTo skdjsk

With data5.Recordset
     If .AbsolutePosition > 0 Then
        If IIf(IsNull(!Impresso_ECF), "", !Impresso_ECF) = "S" Then
            MsgBox "A Forma de Pagamento Não pode ser excluida. Ela Ja foi impressa no Cupom Fiscal", vbExclamation, "Exclusão de Forma de Pagamento"
        Else
            If MsgBox("Confirma a exclusão da Forma de Pagamento << " & !grupoforma & " >> ?", vbQuestion + vbYesNo, "Exclusão de Forma de Pagamento") = vbYes Then
               .Delete
               .MoveNext
            End If
        End If
     End If
End With

ExcluirFormaPagamento = True
Exit Function
skdjsk:
MsgBox Err.Description


End Function
Private Sub CODPG_GotFocus()
CODPG.SelStart = 0
CODPG.SelLength = Len(CODPG)
End Sub
 
Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
 
   With data11.Recordset
         
        data11.Recordset.MoveFirst
        If CODPG Like "*#*" Then
           data11.Recordset.Find ("codigo=" & CODPG)
        Else
           data11.Recordset.Find ("descricao='" & CODPG & "'")
        End If
        If Not .EOF Then
           KeyAscii = 0
           grdDataGrid.SetFocus
           SendKeys "{enter}"
           
        Else
           MsgBox "Codigo não encontrado"
        End If
   End With

End If
If KeyAscii = 27 Then
   RecarregarFormDeForma = 0
   Unload Me
End If
Exit Sub
sshsh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codpg_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown Then
       grdDataGrid.SetFocus
End If
End Sub

Private Sub Command1_Click()
On Error GoTo skdjskj
Dim bRetornoCupom As Boolean
bRetornoCupom = True
If Not Command1.Enabled Then Exit Sub
    
If data5.Recordset.RecordCount > 0 And RecarregarFormDeForma = 1 Then
    If Trim(CheckOut.txCodCliente) <> "0" Then
       CheckOut.Cliente.RecordSource = "select * from clientes where codigo=" & CheckOut.txCodCliente & " and loja=" & Form1.lojaAtual.Recordset!Codigo
       CheckOut.Cliente.Refresh
       If Not AutorizaVenda(CheckOut.txCodCliente, CheckOut.dcCliente, IIf(IsNull(CheckOut.Cliente.Recordset!salarioatual), 0, CheckOut.Cliente.Recordset!salarioatual), CheckOut.NumeroVenda) Then Exit Sub
    End If
    Command1.Enabled = False
    CheckOut.bVendaFinalizada = True
    CheckOut.BloqueiaCampos False
    txfoco.SetFocus
    BlockInput (True)
    
    If Not CheckOut.Image2.Visible Then
       bRetornoCupom = FinalizaNota(IIf(IsNumeric(CheckOut.txCodCliente), Val(CheckOut.txCodCliente), 0), Form1.lojaAtual.Recordset!Codigo)
    End If
    
    If bRetornoCupom Then
       
       If FechaVenda Then
          bPodeLiberarVendaCredAtraso = False
          bPodeLiberarVendaAcimaDoLimite = False
       Else
          BlockInput (False)
          Exit Sub
       End If
    
    End If
    'Me.Visible = False
    
    BlockInput (False)
    
    Command1.Enabled = True
    
    If bRetornoCupom Or bSituacaoTransacaoTef = 3 Then
       Unload Me
    Else
       RecarregarFormDeForma = 1
    End If
End If

Exit Sub
skdjskj:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Sub
Function FinalizaCupom() As Integer
On Error GoTo dfjdkj

    nRetorno = 0

Exit Function
dfjdkj:
MsgBox Err.Description
Resume Next
End Function
Private Function FinalizaNota(Optional nCodigoCliente As Long, Optional nLoja As Integer) As Boolean
On Error GoTo skjdskj
If CheckOut.Command5.Caption = "+" Then
   nRetCupom = FinalizaCupomFiscal(nCodigoCliente, nLoja)
   If nRetCupom = 0 Then
      Exit Function
   End If
Else
    FinalizaOrcamento (nCodigoCliente)
End If

FinalizaNota = True

Exit Function
skjdskj:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)

End Function

Private Sub FinalizaOrcamento(Optional nCodigoCliente As Long)
On Error GoTo skdjskdjsk

    Open CheckOut.vPortaImpressao For Output As #1

    Print #1, "------------------------------------------------"
    If CCur(DESCONTO) > 0 Then
       Print #1, Padl("VALOR BRUTO   : R$ " & Format(VALORVENDA, "###0.00"), 47, " ")
       Print #1, Padl("DESCONTO      : R$ " & Format(DESCONTO, "###0.00"), 47, " ")
    End If
       Print #1, Padl("VALOR DA VENDA: R$ " & Format(TOTALVENDA, "###0.00"), 47, " ")
    Print #1, "------------------------------------------------"
    Print #1, "FORMA DE PAGAMENTO"
    With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                Print #1, Padl(!grupoforma & " - R$ " & Format(!valor, "###0.00"), 47, " ")
                .MoveNext
           Wend
        End If
    End With
    If Len(Trim(MaskEdBox1)) > 0 Then
       Print #1, Padl("DINHEIRO - R$ " & Format(MaskEdBox1, "###0.00"), 47, " ")
    End If
    If Len(Trim(MaskEdBox2)) > 0 Then
       Print #1, Padl("TROCO    - R$ " & Format(MaskEdBox2, "###0.00"), 47, " ")
    End If
    Print #1, "------------------------------------------------"
    Print #1, Padl(IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "DINNAMUS AUTOMACAO", Form1.lojaAtual.Recordset!mensagem), 47, " ")
    Print #1, " "
    Print #1, " "
    Print #1, " "
    If nCodigoCliente > 0 And nCodigoCliente <> IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao) Then
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, "------------------------------------------------"
        Print #1, "            ASSINATURA DO CLIENTE"
        Print #1, " "
        Print #1, " "
        Print #1, " "
    End If
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    
    Printer.EndDoc
    
    Close #1

Exit Sub
skdjskdjsk:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Sub
Function FinalizaCupomFiscal(Optional nCodigoCliente As Long, Optional nLoja As Integer) As Integer
On Error GoTo djskjdsk
nRetornoFinalizacao = 1
   
    If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        
        Dim nRetControleCupomFiscal As Boolean
        
        If VerSeAImpressoraBematechEstaLigada Then
            BlockInput False
            If FinalizaCupomFiscalBematech(nCodigoCliente, nLoja) <> 1 Then
               BlockInput (False)
               MsgBox "Não foi possivel finalizar o cupom fiscal", vbExclamation
               FinalizaCupomFiscal = 0
               BlockInput (True)
               Exit Function
            Else
                FinalizaCupomFiscal = 1
            End If
        Else
           FinalizaCupomFiscal = 0
           Exit Function
        End If
    
    ElseIf vECF = "Daruma" Then
           
           If Not VerSeAImpressoraEstaLigada() Then
              BlockInput (False)
              MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
              FinalizaCupomFiscal = 0
              BlockInput (True)
              Exit Function
           Else
                If FinalizaCupomFiscalDaruma(nCodigoCliente, nLoja) <> 1 Then
                   BlockInput (False)
                   MsgBox "Não foi possivel imprimir o item", vbExclamation
                   FinalizaCupomFiscal = 0
                   BlockInput (True)
                   Exit Function
                End If
           End If
           
    ElseIf vECF = "NCR" Then
    
    ElseIf vECF = "Corisco" Then
    
    End If
 
ImprimiItemNaImpressora = 1

Exit Function
djskjdsk:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Function

Function FinalizaCupomFiscalBematech(Optional nCodigoCliente As Long, Optional nLoja As Integer) As Integer
On Error GoTo kdjfdkjk
    
    Dim vControleCupomFiscal As Boolean
    vControleCupomFiscal = False
    nValorDinheiro = 0
    nRetorno = 1
    
    If data5.Recordset.RecordCount > 0 Then
       data5.Recordset.MoveFirst
       While Not data5.Recordset.EOF
           If data5.Recordset!forma = "1.1" Then
              nValorDinheiro = nValorDinheiro + data5.Recordset!valor
           Else
              nValorRecebido = data5.Recordset!valor
           End If
           data5.Recordset.MoveNext
       Wend
       
       cMensagemFechamento = PadC(IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "AUTOMAÇÃO DINNAMUS-DTI", Trim(Form1.lojaAtual.Recordset!mensagem)), "24") & vbCrLf
       cMensagemFechamento = cMensagemFechamento & "Venda N. " & IIf(Len(Trim(CheckOut.NumeroVenda.Caption)) <= 0, " ", CheckOut.NumeroVenda.Caption) & " - Responsável:" & vNomeUsuario & vbCrLf
       If nCodigoCliente > 0 Then
          Dim clDadosCliente As New Collection
          Set clDadosCliente = CheckOut.DadosCliente(nCodigoCliente, nLoja)
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
          cMensagemFechamento = cMensagemFechamento & Trim(Str(nCodigoCliente)) & " " & clDadosCliente.Item(1) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "CPF     : " & clDadosCliente(6) & "    RG: " & clDadosCliente(7) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Endereço: " & clDadosCliente(2) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Bairro  : " & clDadosCliente(3) & "    Cidade: " & clDadosCliente(4) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
       End If
       cMensagemFechamento = cMensagemFechamento & PadC(">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", 24)
      
       nDescontoNota = FormatarNumero(IIf(Len(Trim(DESCONTO)) = 0, "0.00", DESCONTO))
       nValorPago = FormatarNumero(IIf(Len(Trim(MaskEdBox1)) = 0, "0", MaskEdBox1))
       If nValorDinheiro = CCur(TOTALVENDA) Then ' Venda Avista
           While vControleCupomFiscal = False
                 RetornoBematech = Bematech_FI_FechaCupom("DINHEIRO", "D", "$", nDescontoNota, nValorPago, cMensagemFechamento)
                 vRetorno = VerificaRetornoImpressora("", "", "Finalizando Cupom Fiscal", False)
                 If vRetorno < 1 Then
                    BlockInput (False)
                    If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                        BlockInput (True)
                        vControleCupomFiscal = True
                        FinalizaCupomFiscalBematech = 0
                        RetornoBematech = CancelamentoCupomBematechNoMeio
                        Exit Function
                    End If
                    BlockInput (True)
                 Else
                    vControleCupomFiscal = True
                 End If
           Wend
       Else
            vControleCupomFiscal = False
            While vControleCupomFiscal = False
                  RetornoBematech = Bematech_FI_IniciaFechamentoCupom("D", "$", nDescontoNota)
                  vRetorno = VerificaRetornoImpressora("", "", "Finalizando Cupom Fiscal", False)
                  If vRetorno < 1 Then
                     BlockInput (False)
                     If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                         BlockInput (True)
                         vControleCupomFiscal = True
                         FinalizaCupomFiscalBematech = 0
                         RetornoBematech = CancelamentoCupomBematechNoMeio
                         Exit Function
                     End If
                     BlockInput (True)
                  Else
                     vControleCupomFiscal = True
                  End If
            Wend
             Dim vTEF  As String
             Dim nValorVendaTEF As Currency
             Dim cNomeFormaDePagamentoTEF  As String
             Dim cNumeroVenda As String
             Dim bVendaTEF As Boolean
             
            
            
             
            vControleCupomFiscal = False
            With data5.Recordset
                .MoveFirst
                cNumeroVenda = CStr(data5.Recordset!Codigo)
                While Not .EOF
                      vTEF = ""
                      vControleCupomFiscal = False
                      If ControleTEF = "S" Then
                          vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
                      Else
                          vTEF = ""
                      End If
                    
                    If vTEF = "S" Then 'Venda TEF
                       nValorVendaTEF = data5.Recordset!valor
                       cNomeFormaDePagamentoTEF = data5.Recordset!grupoforma
                       BlockInput False
                       If Not PrepararVendaTEF(cNumeroVenda, nValorVendaTEF, cNomeFormaDePagamentoTEF, CStr(cMensagemFechamento)) Then Exit Function
                       BlockInput True
                       bVendaTEF = True
                       
                    Else
                        While vControleCupomFiscal = False
                              If IsNull(data5.Recordset!Impresso_ECF) Then
                                 nrat5 = tiraVirgula(CStr(Format(data5.Recordset!valor, "###,###.00")))
                                 nrat6 = FormatarNumero(data5.Recordset!valor)
                                 RetornoBematech = Bematech_FI_EfetuaFormaPagamento(Left(data5.Recordset!grupoforma, 16), FormatarNumero(data5.Recordset!valor))
                                 vRetorno = VerificaRetornoImpressora("", "", "Imprimindo Formas de Pagamentos", False)
                                 If vRetorno < 1 Then
                                    BlockInput (False)
                                    If MsgBox("Não foi possivel finalizar o CUPOM FISCAL (" & vRetorno & "). Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                                       BlockInput (True)
                                       vControleCupomFiscal = True
                                       FinalizaCupomFiscalBematech = 0
                                       RetornoBematech = CancelamentoCupomBematechNoMeio
                                       Exit Function
                                    End If
                                    BlockInput (True)
                                 Else
                                    vControleCupomFiscal = True
                                    data5.Recordset!Impresso_ECF = "S"
                                    .Update
                                 End If
                              Else
                                  vControleCupomFiscal = True
                              End If
                        
                        Wend
                        vControleCupomFiscal = False
                    End If
                    .MoveNext
                Wend
            End With
            
            'Exit Function
            'cMensagem = IIf(IsNull(cMensagemFechamento), "Dinnamus - Dinnamizando sua Empresa", Trim(cMensagemFechamento))
            'resp = String(MAXRESP, 0)
            
            nRetControleCupomFiscal = False
            vControleCupomFiscal = False
            If Not bVendaTEF Then
                While vControleCupomFiscal = False
                    RetornoBematech = Bematech_FI_TerminaFechamentoCupom(cMensagemFechamento)
                    vRetorno = VerificaRetornoImpressora("", "", "Fechamento do Cupom Fiscal", False)
                    If vRetorno < 1 Then
                           BlockInput (False)
                           If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                                BlockInput (True)
                                vControleCupomFiscal = True
                                FinalizaCupomFiscalBematech = 0
                                RetornoBematech = CancelamentoCupomBematechNoMeio
                                Exit Function
                            End If
                            BlockInput (True)
                    Else
                       vControleCupomFiscal = True
                    End If
                Wend
            End If
        End If
    
    FinalizaCupomFiscalBematech = 1

End If
   
FinalizaCupomFiscalBematech = 1
Exit Function
kdjfdkjk:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Function

Function PrepararVendaTEF(cNumeroCupomFiscal As String, nValorVendaTEF As Currency, cNomeFormaDePagamentoTEF As String, Optional cMensagemFechamento As String) As Boolean
On Error GoTo dkfjdkj

If nValorVendaTEF > 0 Then

   Me.Enabled = False
   EntrandoEmVendaTEF = 1
   nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , cNomeFormaDePagamentoTEF, "Checkout", cMensagemFechamento)
   EntrandoEmVendaTEF = 0
   Me.Enabled = True
   If nRetornoVendaTef = 0 Then Exit Function
   
End If

PrepararVendaTEF = True

Exit Function

dkfjdkj:
MsgBox Err.Description

End Function
Function FinalizaCupomFiscalDaruma(Optional nCodigoCliente As Long, Optional nLoja As Integer) As Integer
On Error GoTo kdjfdkjk
nValorDinheiro = 0
nRetorno = 1

     If data5.Recordset.RecordCount > 0 Then
        
        data5.Recordset.MoveFirst
        While Not data5.Recordset.EOF
                  
                  If data5.Recordset!forma = "1.1" Then
                     nValorDinheiro = nValorDinheiro + data5.Recordset!valor
                  Else
                     nValorRecebido = data5.Recordset!valor
                  End If
               
               data5.Recordset.MoveNext
        Wend
        nDescontoNota = FormatarNumero(IIf(Len(Trim(DESCONTO)) = 0, "0.00", DESCONTO))
        nValorPago = FormatarNumero(IIf(Len(Trim(MaskEdBox1)) = 0, "0", MaskEdBox1))
        
        cMensagemFechamento = "Caixa: " & CodOperadorCaixa & " - " & vNomeUsuarioCaixa & vbCrLf
        cMensagemFechamento = cMensagemFechamento & "Usuario: " & CodUsuario & " - " & vNomeUsuario & vbCrLf
        cMensagemFechamento = cMensagemFechamento & "Nota de Venda Nº " & Trim(IIf(Len(Trim(CheckOut.Operador.Caption)) > 0, CheckOut.NumeroVenda.Caption, "")) & vbCrLf
        
        If nCodigoCliente > 0 Then
          Dim clDadosCliente As New Collection
          Set clDadosCliente = CheckOut.DadosCliente(nCodigoCliente, nLoja)
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
          cMensagemFechamento = cMensagemFechamento & Trim(Str(nCodigoCliente)) & " " & clDadosCliente.Item(1) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "CPF     : " & clDadosCliente(6) & "    RG: " & clDadosCliente(7) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Endereço: " & clDadosCliente(2) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Bairro  : " & clDadosCliente(3) & "    Cidade: " & clDadosCliente(4) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
        End If
        
         
        cMensagemFechamento = cMensagemFechamento & IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", Trim(Form1.lojaAtual.Recordset!mensagem)) & vbCrLf & "------------------------------------------------"
        
        If nValorDinheiro = CCur(TOTALVENDA) Then ' Venda Avista
           BlockInput (False)
           If Not VerSeAImpressoraEstaLigada() Then
              MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
              FinalizaCupomFiscalDaruma = 0
              BlockInput (True)
              Exit Function
           Else
              BlockInput (True)
              nRet = Daruma_FI_FechaCupom("DINHEIRO", "D", "$", nDescontoNota, nValorPago, cMensagemFechamento)
              If nRet <> 1 Then
                 BlockInput (False)
                 FinalizaCupomFiscalDaruma = 0
                 BlockInput (True)
                 Exit Function
              End If
           End If
        Else
              BlockInput (False)
              If Not VerSeAImpressoraEstaLigada() Then
                  MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
                  FinalizaCupomFiscalDaruma = 0
                  BlockInput (True)
                  Exit Function
               Else
                  BlockInput (True)
                  nRet = Daruma_FI_IniciaFechamentoCupom("D", "$", nDescontoNota)
                  If nRet <> 1 Then
                     BlockInput (False)
                     FinalizaCupomFiscalDaruma = 0
                     BlockInput (True)
                     Exit Function
                  End If
               End If
               With data5.Recordset
                    .MoveFirst
                    While Not .EOF
                              BlockInput (False)
                              If Not VerSeAImpressoraEstaLigada() Then
                                 MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
                                 FinalizaCupomFiscalDaruma = 0
                                 BlockInput (True)
                                 Exit Function
                              Else
                                 nRet = Daruma_FI_EfetuaFormaPagamento(data5.Recordset!grupoforma, FormatarNumero(data5.Recordset!valor))
                                 If nRet <> 1 Then
                                    BlockInput (False)
                                    FinalizaCupomFiscalDaruma = 0
                                    BlockInput (True)
                                    Exit Function
                                 End If
                              End If
                              .MoveNext
                    Wend
               End With
               BlockInput (False)
               If Not VerSeAImpressoraEstaLigada() Then
                  MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
                  FinalizaCupomFiscalDaruma = 0
                  BlockInput (True)
                  Exit Function
               Else
                    nRet = Daruma_FI_TerminaFechamentoCupom(cMensagemFechamento)
                    If nRet <> 1 Then
                        BlockInput (False)
                        FinalizaCupomFiscalDaruma = 0
                        BlockInput (True)
                        Exit Function
                    End If
               End If
               
         End If
     FinalizaCupomFiscalDaruma = 1

End If
   
FinalizaCupomFiscalDaruma = 1
Exit Function
kdjfdkjk:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Function

Private Sub Command1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   RecarregarFormDeForma = 0
   Unload Me
End If
End Sub

Private Sub Command2_Click()

End Sub

Private Sub DBGrid3_KeyPress(KeyAscii As Integer)
    On Error GoTo SKDJHSKDJS
 
 
 
If KeyAscii = 13 Then
    If data5.Recordset.RecordCount > 0 Then
    
       KeyAscii = 0
       data5.Recordset.MoveFirst
       If data5.Recordset.RecordCount = 1 And data5.Recordset!forma = "1.1" Then
          With data5.Recordset
               .MoveFirst
               nTotal = 0
               While Not .EOF
                         nTotal = nTotal + !valor
                         .MoveNext
               Wend
               If nTotal < CCur(TOTALVENDA) Then
                   grdDataGrid.Visible = True
                   CODPG.Visible = True
                   CODPG.SetFocus
                   RecriaParcelas
                   Exit Sub
               End If
               .MoveFirst
          End With
          MaskEdBox1 = TOTALVENDA
          totalvendaavista = nTotal
          MaskEdBox1.SelStart = 0
          MaskEdBox1.SelLength = Len(MaskEdBox1)
          MaskEdBox1.SetFocus
       Else
       With data5.Recordset
               .MoveFirst
               nTotal = 0
               While Not .EOF
                         nTotal = nTotal + !valor
                         .MoveNext
               Wend
               If nTotal < CCur(TOTALVENDA) Then
                   grdDataGrid.Visible = True
                   CODPG.Visible = True
                   CODPG.SetFocus
                   RecriaParcelas
                   Exit Sub
               End If
               .MoveFirst
                
          End With
         If CheckOut.Command3.Caption = "C/&Gaveta" Then
            If CheckOut.Command5.Caption = "+" Then
               If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
                   RetornoBematech = Bematech_FI_AcionaGaveta()
                   vRetorno = VerificaRetornoImpressora("", "", "Abertura de Gaveta", False)
                   If vRetorno < 1 Then
                     MsgBox "Não foi possivel ABRIR a gaveta de dinheiro. Favor verificar a impressora."
                   End If
               ElseIf vECF = "Daruma" Then
                   If VerSeAImpressoraEstaLigada() Then
                      nRet = Daruma_FI_AbrePortaSerial()
                   Else
                      MsgBox "Impressora fiscal não responde", vbInformation, "DinnamuS"
                   End If
                   iRetorno = Daruma_FI_AcionaGaveta()
                   i1Retorno = Daruma_FI_FechaPortaSerial()
               ElseIf vECF = "NCR" Then
               
               ElseIf vECF = "Corisco" Then
               
               End If
            Else
               DoEvents
               adoCaixas.RecordSource = "SELECT* FROM caixas WHERE codigo = " & Form1.CODCAIXA & "AND Loja=" & Form1.lojaAtual.Recordset!Codigo
               adoCaixas.Refresh
               With adoCaixas.Recordset
                   If .RecordCount > 0 Then
                       Open Replace(GetImpressoraOrcamento, ":", "") For Output As #1
                       If !ImpressoraNaoFiscal = "Daruma" Then
                           Print #1, Chr(27) & "p" ' Muda o passo p/ 8 LPP
                       ElseIf !ImpressoraNaoFiscal = "Bematech" Then
                           Print #1, Chr(27) & Chr(118) & Chr(140)
                       End If
                       Print #1, "" ' Salta uma linha
                       Close #1
                   End If
               End With
            End If
         End If
         ntotalvendaavista = 0
         
         With data5.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                   If !forma = "1.1" Then
                      ntotalvendaavista = ntotalvendaavista + !valor
                   End If
                   .MoveNext
                 Wend
              End If
         End With
         If ntotalvendaavista > 0 Then
            MaskEdBox1 = ntotalvendaavista
            MaskEdBox1.SetFocus
            MaskEdBox1.SelStart = 0
            MaskEdBox1.SelLength = Len(MaskEdBox1)
         Else
            Command1.SetFocus
         End If
       End If
    End If
ElseIf KeyAscii = 27 Then
   RecarregarFormDeForma = 0
   Unload Me
Else
   With data5.Recordset
        If .AbsolutePosition > 0 Then
           If IIf(IsNull(!Impresso_ECF), "", !Impresso_ECF) = "S" Then
               KeyAscii = 0
           End If
        End If
   End With
End If
Exit Sub
SKDJHSKDJS:

MsgBox Err.Description
Resume Next

End Sub
Private Sub RecriaParcelas()
On Error GoTo msgErroGrades

                     
                    ntotalavista = 0
                                        
                    'data5.Recordset.Update
                     
                    If data5.Recordset.RecordCount > 0 Then
                       data5.Recordset.MoveLast
                    End If
                    data7.RecordSource = "select * from parcorc where codigo=" & CheckOut.NumeroVenda
                    data7.Refresh
                    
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
                    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo=" & data5.Recordset!idforma
                    tabparcelas.Refresh
                    
                    While Not tabparcelas.Recordset.EOF
                      With data7.Recordset
                            .Find ("controle='" & data5.Recordset!controle & "'")
                            cTipoDoc = !tipodoc
                            cDestino = !Destino
                            data7.Recordset.MoveFirst
                             If .EOF Then
                                .AddNew
                             End If
                             
                             nValorParcelado = data5.Recordset!valor
                             
                             nDias = Val(tabparcelas.Recordset!dias)
                             If nDias = 0 Then
                                nDias = data5.Recordset!dias
                             End If
                             nPerc = tabparcelas.Recordset!percentual
                             data7.Recordset.Find ("parcela=" & nParc)
                             !Codigo = CheckOut.NumeroVenda
                             !parcela = nParc
                             !Data = DateAdd("d", Val(nDias), Date)
                             !valor = nValorParcelado * Val(nPerc) / 100
                             !tipodoc = cTipoDoc
                             !Destino = cDestino
                             !controle = data5.Recordset!controle
                             nParc = nParc + 1
                             data7.Recordset.Update
                             data7.Recordset.MoveNext
                        End With
                        tabparcelas.Recordset.MoveNext
                     Wend
                     data5.Recordset.MoveFirst

                  data7.Refresh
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

Private Sub dbgrid3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skdjsk

If KeyCode = vbKeyDelete Then
   With data5.Recordset
        If .AbsolutePosition > 0 Then
           If IIf(IsNull(!Impresso_ECF), "", !Impresso_ECF) = "S" Then
               data5.Refresh
           End If
        End If
   End With
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub dbgrid3_LostFocus()
On Error GoTo skdjskjk

With data5.Recordset
     
     If .RecordCount > 0 Then
        Dim nChaveunica As Long
        If .AbsolutePosition <= 0 Then
           .MoveFirst
        End If
        nChaveunica = !IDUNICO
        .MoveFirst
        nTotalVenda = 0
        While Not .EOF
                  nTotalVenda = nTotalVenda + !valor
                  .MoveNext
        Wend
        .MoveFirst
        .Find ("idunico=" & nChaveunica)
        
        If nTotalVenda > CCur(TOTALVENDA) Then
            MsgBox "O valor informado nas FORMA DE PAGAMENTO, e superior ao valor da nota", vbExclamation, "DinnamuS"
            dbgrid3.SetFocus
            
            SendKeys "{right}"
        End If
     End If
End With


Exit Sub
skdjskjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DESCONTO_GotFocus()
On Error GoTo skdjskj

    DESCONTO.SelStart = 0
    DESCONTO.SelLength = Len(DESCONTO)
    Total = VALORVENDA
    MaskEdBox1 = 0
    MaskEdBox2 = 0
    LimparFormas

Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub LimparFormas()
On Error GoTo skdjskj

With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  .Delete
                  .MoveNext
        Wend
     End If
End With
data5.Refresh
Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub DESCONTO_KeyPress(KeyAscii As Integer)
On Error GoTo DKFJDKFJDK

If KeyAscii = 13 Then
   TOTALVENDA = Truncamento(CCur(VALORVENDA) - CCur(IIf(Len(Trim(DESCONTO)) = 0, 0, DESCONTO)))
   ntotalavista = TOTALVENDA
   CODPG.Visible = True
   With data5.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          CODPG = !grupoforma
       End If
   End With
   grdDataGrid.Visible = True
   CODPG.SetFocus
End If
If KeyAscii = 27 Then
   RecarregarFormDeForma = 0
   Unload Me
End If
Exit Sub
DKFJDKFJDK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DESCONTO_LostFocus()
On Error GoTo dfkjfdjk

If Len(Trim(DESCONTO)) = 0 Or Not IsNumeric(DESCONTO) Then
   DESCONTO = 0
Else
   If CCur(DESCONTO) > 0 Then
      If CCur(DESCONTO) >= CCur(VALORVENDA) Then
         MsgBox "Desconto não permitido", vbExclamation, "DinnamuS"
         DESCONTO = 0
         TOTALVENDA = VALORVENDA
         DESCONTO.SetFocus
         Exit Sub
      End If
      LiberarComSenha.Show 1
      If LiberadoDesconto = "" Then
         MsgBox "Você não possui PERMISSÃO para efetuar esta operação ", vbExclamation, "DinnamuS"
         TOTALVENDA = CCur(VALORVENDA)
         ntotalavista = TOTALVENDA
         DESCONTO = 0
         DESCONTO.SetFocus
         Exit Sub
      End If
   End If
End If

Exit Sub
dfkjfdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo dfkjdkjfd
BlockInput (True)
If RecarregarFormDeForma = 0 Then
    RecarregarFormDeForma = 1
     
    If CheckOut.dadosorc.Recordset!Codigo <= 0 Or CCur(CheckOut.Total) <= 0 Then
        BlockInput (False)
        MsgBox "Não foi possivel abrir a tela de Finalização de Venda. Tente novamente.", vbInformation, "Automação DinnamuS"
 
        Unload Me
    End If
     
    VALORVENDA = Truncamento(CheckOut.Total)
    DESCONTO = 0
    TOTALVENDA = Truncamento(CheckOut.Total)
    DESCONTO.SetFocus
    
    data11.RecordSource = "SELECT * FROM TIPOSDEPAGAMENTOS WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND (tipodoc='Cupom Fiscal' OR tipodoc='Orçamento') AND ((Bloqueado <> 1) OR (Bloqueado IS NULL))"
    data11.Refresh
    
    data5.RecordSource = "select * from pagtoorc where codigo=" & CheckOut.NumeroVenda
    data5.Refresh
     
    With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
             .Delete
                  
             .MoveNext
           Wend
        End If
    End With
     
    data7.RecordSource = "select * from parcorc where codigo=" & CheckOut.NumeroVenda
    data7.Refresh
    
    With data7.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
             .Delete
             .MoveNext
           Wend
        End If
    End With
    
    If data11.Recordset.RecordCount > 0 Then
        data11.Recordset.MoveFirst
        CODPG = data11.Recordset!descricao
    End If

End If
BlockInput (False)
 
Exit Sub
dfkjdkjfd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Erro

    If KeyAscii = 27 Then
       If bSituacaoTransacaoTef = 2 Then
          If MsgBox("Você escolheu TROCAR A FORMA DE PAGAMENTO. Se a tela atual for fechado o sistema ira cancelar o cupom Fiscal." & vbCrLf & vbCrLf & UCase("Deseja realmente cancelar este cupom fiscal?"), vbExclamation + vbYesNo, "Venda TEF") = vbYes Then
             If CheckOut.VerificarPermissaoCancelamento Then
                CheckOut.CancelarNotaCheckOut
             Else
                Exit Sub
             End If
          Else
             Exit Sub
          End If
       End If
       RecarregarFormDeForma = 0
       Unload Me
       
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo Erro
    
    RecarregarFormDeForma = 0
    FormaPagtoCheckout.Top = CheckOut.Top
    FormaPagtoCheckout.Left = (CheckOut.Left - 30) + ((CheckOut.Width / 2) - (Me.Width / 2))
    FormaPagtoCheckout.Height = CheckOut.Height
    Label7.Width = FormaPagtoCheckout.Width
    txfoco.Left = Command1.Left
    MaskEdBox1 = ""
    CODPG.Visible = True
    grdDataGrid.Visible = True
    MaskEdBox2 = ""

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
On Error GoTo ssj
If KeyAscii = vbKeyBack Then
   CODPG.SetFocus
End If
If KeyAscii = 13 Then
    data5.Refresh
    ntotalavista = 0
    nValorAtrib = 0
    If data5.Recordset.RecordCount > 0 Then
    data5.Recordset.MoveFirst
    While Not data5.Recordset.EOF
          ntotalavista = Truncamento(ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor))
          nValorAtrib = Truncamento(nValorAtrib + data5.Recordset!valor)
          data5.Recordset.MoveNext
    Wend
    End If
    With data5.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          .Find ("codforma =" & data11.Recordset!Codigo)
          If Not .EOF Then
          '   MsgBox "Esta forma de Pagamento ja foi selecionada", vbExclamation, "DinnamuS"
          '   Exit Sub
          End If
       End If
       
       
       dPrimeiroVencimento = CDate("01/01/01")
       nParcelasAReceber = 0
       If data11.Recordset!utilizacheque = "N" Then  ' UtilizaCheque - Controla o detalhamento de parcelas
          DetalheForma.nDiasIntervalo = IIf(IsNull(data11.Recordset!intervalo), 30, data11.Recordset!intervalo)
          DetalheForma.vFormulario = "CheckOut"
          DetalheForma.vTipoPagamento = data11.Recordset!Destino
          DetalheForma.Show 1
          If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
             Exit Sub
          End If
       End If
              
       
        .AddNew
        !Codigo = CheckOut.NumeroVenda
        !codforma = data11.Recordset!Codigo
        !forma = data11.Recordset!grupoforma
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        !grupoforma = data11.Recordset!descricao
        !idforma = data11.Recordset!chaveunica
        !valor = Replace(TOTALVENDA, ",", ".")
        !TEF = IIf(IsNull(data11.Recordset!TEF), "N", data11.Recordset!TEF)
        !datafat = Date
        !Destino = data11.Recordset!Destino
        !Cartao = data11.Recordset!Cartao
        !avista = data11.Recordset!avista
        !letra = data11.Recordset!letra
        data5.Recordset.Update
        !valor = Truncamento(!valor - nValorAtrib)
        data5.Recordset.MoveLast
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
           
              data5.Recordset!forma = data11.Recordset!grupoforma
              data5.Recordset!grupoforma = data11.Recordset!descricao
              data5.Recordset!dias = 0
              data5.Recordset!datafat = Date
              cControle = Mid(Time, 7, 2)
              data5.Recordset!controle = cControle
              data5.Recordset!valor = Replace(TOTALVENDA, ",", ".")
              data5.Recordset.Update
              data5.Recordset!valor = Truncamento(data5.Recordset!valor - nValorAtrib)
              tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!idforma & "'"
              tabparcelas.Refresh
              nValorParcelado = data5.Recordset!valor
              If data7.Recordset Is Nothing Then
                 data7.Refresh
              End If
              If data7.Recordset.RecordCount > 0 Then
                 data7.Recordset.MoveLast
                 nParc = data7.Recordset!parcela + 1
              Else
                 nParc = 1
              End If
              nPrimeiro = 0
              
              If cDestino = "Cheques Recebidos" Then
                   ChequesOrc.datPrimaryrs.RecordSource = "select * from chequesorcamento where orc='" & CheckOut.dadosorc.Recordset!Codigo & "'"
                   ChequesOrc.datPrimaryrs.Refresh
                   If ChequesOrc.datPrimaryrs.Recordset.RecordCount > 0 Then
                       With ChequesOrc.datPrimaryrs.Recordset
                           While Not .EOF
                               .Delete
                               .MoveFirst
                           Wend
                       End With
                   End If
              End If
              
               
              If data11.Recordset!utilizacheque = "N" Then
              
                   nParcelasAtual = 1
                   nValorParcela = Round(nValorParcelado / nParcelasAReceber, 2)
                   nValorDiferenca = Round(nValorParcelado - (nValorParcela * nParcelasAReceber), 2)
                       
                   While nParcelasAtual <= nParcelasAReceber
                       If nParcelasAtual = 1 Then
                           dDataVencimento = dPrimeiroVencimento
                       Else
                           dDataVencimento = DateAdd("M", nParcelasAtual - 1, dPrimeiroVencimento)
                       End If
                       If nParcelasAReceber = nParcelasAtual Then
                          nValorParcela = nValorParcela + nValorDiferenca
                       End If
                       If cDestino = "Cheques Recebidos" Then
                          
                           data4.RecordSource = "select * from clientes where  codigo=" & CheckOut.txCodCliente & " and loja=" & Form1.lojaAtual.Recordset!Codigo
                           data4.Refresh
                           
                           data4.Recordset.MoveFirst
                           If Not IsNull(data4.Recordset!CPF) Then
                              cCpf = data4.Recordset!CPF
                           Else
                              cCpf = ""
                           End If
                           Incluir_cheque CheckOut.NumeroVenda, nParc, emissao, dDataVencimento, nValorParcela, CheckOut.dcCliente, CheckOut.dcCliente, cCpf, cCpf, CheckOut.txCodCliente, cControle
                           naofaz = "S"
                       End If
                       Incluir_Parcorc CheckOut.NumeroVenda, nParc, dDataVencimento, nValorParcela, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
                       nParc = nParc + 1
                       nParcelasAtual = nParcelasAtual + 1
                   Wend
              Else
                   With tabparcelas.Recordset
                       If .RecordCount > 0 Then
                           .MoveFirst
                           While Not .EOF
                                   nDias = Val(!dias)
                                   nPerc = !percentual
                                   cTipo = "" ' Duplicata normal
                                   If cDestino = "Cheques Recebidos" Then
                                       data4.RecordSource = "select * from clientes where codigo=" & Val(CheckOut.txCodCliente)
                                       data4.Refresh
                                       data4.Recordset.MoveFirst
                                       If Not IsNull(data4.Recordset!CPF) Then
                                           cCpf = data4.Recordset!CPF
                                       Else
                                          cCpf = ""
                                       End If
                                        
                                       Incluir_cheque CheckOut.NumeroVenda, nParc, emissao, DateAdd("d", Val(nDias), Date), nValorParcelado * Val(nPerc) / 100, dbcombo1, dbcombo1, cCpf, cCpf, CheckOut.txCodCliente, cControle
                                       naofaz = "S"
                                   End If
                                   Incluir_Parcorc CheckOut.NumeroVenda, nParc, DateAdd("d", Val(nDias), Date), nValorParcelado * Val(nPerc) / 100, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
                                   nParc = nParc + 1
                                   .MoveNext
                           Wend
                       End If
                   End With
              End If
                   
              If cDestino = "Cheques Recebidos" Then
                 naofaz = "S"
                 ChequesOrc.Show 1
                 naofaz = "S"
              End If

grdDataGrid.Visible = False
CODPG.Visible = False

If KeyAscii = 13 Then
   With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           nvlinf = 0
           While Not .EOF
                    nvlinf = Truncamento(nvlinf + !valor)
                    .MoveNext
           Wend
           vlinformado = nvlinf
           vlAreceber = Truncamento(CCur(totalmov) - nvlinf)
        End If
        .MoveFirst
      
   End With
End If

KeyAscii = 0
dbgrid3.SetFocus
SendKeys "{right}" + "{right}" + "{right}"

Exit Sub
End If
If KeyAscii = 27 Then

grdDataGrid.Visible = False
DBGRID1.SetFocus
CODPG.Visible = False
 
Exit Sub
End If

Exit Sub
ssj:
MsgBox Err.Description
Resume Next

End Sub
Function RetornaValorVendaAvista() As Currency
On Error GoTo kdjsakdja
      nvalorVendaAV = 0
      With data5.Recordset
           If .RecordCount > 0 Then
              .MoveFirst
              While Not .EOF
                        If !forma = "1.1" Then
                           nvalorVendaAV = nvalorVendaAV + !valor
                        End If
                        .MoveNext
              Wend
           End If
      End With
      RetornaValorVendaAvista = nvalorVendaAV
Exit Function
kdjsakdja:
MsgBox Err.Description
Resume Next
End Function



Private Sub MaskEdBox1_GotFocus()
MaskEdBox1.SelStart = 0
MaskEdBox1.SelLength = Len(MaskEdBox1)
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjsdkjs
If KeyAscii = 13 Then
   nValorFaturadoAvista = RetornaValorVendaAvista()
   If CCur(MaskEdBox1) < nValorFaturadoAvista Then
      MsgBox UCase("O valor do dinheiro e inferior ao valor da nota"), vbExclamation, "DinnamuS"
      MaskEdBox1.SelStart = 0
      MaskEdBox1.SelLength = Len(MaskEdBox1)
      Exit Sub
   End If
   MaskEdBox2 = CCur(MaskEdBox1) - nValorFaturadoAvista
   
   AcionaGavetaDinheiro
   
   Command1.SetFocus
End If
If KeyAscii = 27 Then
   RecarregarFormDeForma = 0
   Unload Me
End If
Exit Sub
sdkjsdkjs:
MsgBox Err.Description
Resume Next
End Sub
Function AcionaGavetaDinheiro()
On Error GoTo sdjskdjsk


If CheckOut.Command3.Caption = "C/&Gaveta" Then
        If CheckOut.Command5.Caption = "+" Then
            If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
                RetornoBematech = Bematech_FI_AcionaGaveta()
                vRetorno = VerificaRetornoImpressora("", "", "Abertura de Gaveta", False)
                If vRetorno < 1 Then
                  MsgBox "Não foi possivel ABRIR a gaveta de dinheiro. Favor verificar a impressora."
                End If
            ElseIf vECF = "Daruma" Then
                If VerSeAImpressoraEstaLigada() Then
                   nRet = Daruma_FI_AbrePortaSerial()
                Else
                   MsgBox "Impressora fiscal não responde", vbInformation, "DinnamuS"
                End If
                iRetorno = Daruma_FI_AcionaGaveta()
                i1Retorno = Daruma_FI_FechaPortaSerial()
            ElseIf vECF = "NCR" Then
            
            ElseIf vECF = "Corisco" Then
            
            End If
        Else
            DoEvents
            adoCaixas.RecordSource = "SELECT* FROM caixas WHERE codigo = " & Form1.CODCAIXA & "AND Loja=" & Form1.lojaAtual.Recordset!Codigo
            adoCaixas.Refresh
            With adoCaixas.Recordset
                If .RecordCount > 0 Then
                    Open GetImpressoraOrcamento For Output As #1
                    If !ImpressoraNaoFiscal = "Daruma" Then
                        Print #1, Chr(27) & "p" ' Muda o passo p/ 8 LPP
                    ElseIf !ImpressoraNaoFiscal = "Bematech" Then
                        Print #1, Chr(27) & Chr(118) & Chr(140)
                    End If
                    Print #1, "" ' Salta uma linha
                    Close #1
                End If
            End With
        End If
   End If
   
Exit Function
sdjskdjsk:
MsgBox Err.Description
Resume Next
   
End Function

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   RecarregarFormDeForma = 0
   Unload Me
End If
End Sub

Private Sub TOTALVENDA_GotFocus()
TOTALVENDA.SelStart = 0
TOTALVENDA.SelLength = Len(TOTALVENDA)
End Sub
Function RetornaNomeVendedor(cCodVenda) As String
On Error GoTo dkfjdkj
vendedor.RecordSource = "select * from vendedor where codigo=" & cCodVenda & " and loja=" & Form1.lojaAtual.Recordset!Codigo
vendedor.Refresh
CNOME = ""
If vendedor.Recordset.RecordCount > 0 Then
   CNOME = vendedor.Recordset!nome
End If
RetornaNomeVendedor = CNOME
Exit Function
dkfjdkj:
MsgBox Err.Description
Resume Next
End Function

Private Function FechaVenda() As Boolean
On Error GoTo UpdateErr:

   data5.Refresh
   If data5.Recordset.RecordCount = 0 Then
      BlockInput (False)
      MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Venda"
      BlockInput (True)
      Exit Function
   End If
   ctiponota = "O"
   CheckOut.dadosorc.Recordset!feito = "S"
   CheckOut.dadosorc.Recordset!recebido = "S"
   CheckOut.dadosorc.Recordset!codcliente = IIf(Len(Trim(CheckOut.txCodCliente)) = 0, 0, CheckOut.txCodCliente)
   CheckOut.dadosorc.Recordset!Cliente = IIf(Len(Trim(CheckOut.dcCliente)) = 0, 0, CheckOut.dcCliente)
   CheckOut.dadosorc.Recordset!CODVENDEDOR = CodUsuarioCaixaVenda
   CheckOut.dadosorc.Recordset!vendedor = RetornaNomeVendedor(CodUsuarioCaixaVenda)
   CheckOut.dadosorc.Recordset!controlecx = CheckOut.vCodigoControleCX
   CheckOut.dadosorc.Recordset!CODCAIXA = CodOperadorCaixa
   CheckOut.dadosorc.Recordset!objetoCAIXA = CODCAIXA
   CheckOut.dadosorc.Recordset!valor = TOTALVENDA
   CheckOut.dadosorc.Recordset!totalbruto = VALORVENDA
   CheckOut.dadosorc.Recordset.Update
   cNomeCli = dbcombo1

  CheckOut.itensorc.Refresh
  With CheckOut.itensorc.Recordset
       If .AbsolutePosition + 1 > 0 Then
          CheckOut.itensorc.Recordset.Update
       End If
  End With
  data7.RecordSource = "select * from parcorc where codigo =" & CheckOut.NumeroVenda
  data7.Refresh
  With Form1.lojaAtual.Recordset
        nJuros = IIf(IsNull(!juros), 0, !juros)
        nIncidencia = IIf(IsNull(!incidencia), 0, !incidencia)
        nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
  End With
 
  With CheckOut.dadosorc.Recordset
       data5.Recordset.MoveFirst
       While Not data5.Recordset.EOF
                
                data5.Recordset!controlecx = CheckOut.vCodigoControleCX
                data5.Recordset!CODCAIXA = CodOperadorCaixa
                data5.Recordset!objetoCAIXA = CODCAIXA
                data5.Recordset.Update
                
                If data5.Recordset!Destino = "A Receber & Crediario" Then
                    data6.RecordSource = "select * from caixa where codigo=null"
                    data6.Refresh
                    With data6.Recordset
                        .AddNew
                        !descricao = "Doc Nº " & CheckOut.dadosorc.Recordset!Codigo
                        !TIPO = "Entrada"
                        !conta = data5.Recordset!forma
                        !inicio = "P"
                        !Data = Date
                        !LOJA = Form1.lojaAtual.Recordset!Codigo
                        !valor = Truncamento(data5.Recordset!valor)
                        !CODIGOORC = CheckOut.dadosorc.Recordset!Codigo
                        !CODCAIXA = CodOperadorCaixa
                        !objetoCAIXA = cCodCaixa
                        !controlecx = CheckOut.vCodigoControleCX
                        .Update
                    End With
                   
                   DATA8.Refresh
                   data7.Recordset.MoveFirst
                   
                   While Not data7.Recordset.EOF
                         If data7.Recordset!controle = data5.Recordset!controle Then
                            cImprimeCarne = data7.Recordset!tipodoc
                            DATA8.Recordset.AddNew
                            DATA8.Recordset!TITULO = CheckOut.dadosorc.Recordset!Codigo
                            DATA8.Recordset!digito = data7.Recordset!parcela
                            DATA8.Recordset!codcliente = IIf(Len(Trim(CheckOut.txCodCliente)) = 0, 0, CheckOut.txCodCliente)
                            DATA8.Recordset!nome = IIf(Len(Trim(CheckOut.dcCliente)) = 0, 0, CheckOut.dcCliente)
                            DATA8.Recordset!codforma = data5.Recordset!codforma
                            DATA8.Recordset!forma = data5.Recordset!forma
                            DATA8.Recordset!valor = Truncamento(data7.Recordset!valor)
                            DATA8.Recordset!valorrestante = Truncamento(data7.Recordset!valor)
                            DATA8.Recordset!emissao = Date
                            DATA8.Recordset!vencimento = data7.Recordset!Data
                            DATA8.Recordset!dataresto = data7.Recordset!Data
                            DATA8.Recordset!tipojuros = nTipo
                            DATA8.Recordset!incidencia = nIncidencia
                            DATA8.Recordset!juros = nJuros
                            DATA8.Recordset!Situacao = "N"
                            DATA8.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                            DATA8.Recordset.Update
                            If adoBaixaRec.Recordset Is Nothing Then
                               adoBaixaRec.Refresh
                            End If
                            If baixarec.Recordset Is Nothing Then
                               baixarec.Refresh
                            End If
                            baixarec.Refresh
                            baixarec.Recordset.AddNew
                            baixarec.Recordset!Codigo = DATA8.Recordset!Codigo
                            baixarec.Recordset.Update

                          End If
                          data7.Recordset.MoveNext
                    Wend
                    If cImprimeCarne = "Carnê" Then
                       'ImprimeCarne
                    End If
                    
                ElseIf data5.Recordset!Destino = "Cartao de Credito" Then
                                data6.RecordSource = "select * from caixa where codigo=null"
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Orçamento Nº " & CheckOut.dadosorc.Recordset!Codigo
                                    !TIPO = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !inicio = "P"
                                    !Data = Date
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !valor = Truncamento(data5.Recordset!valor)
                                    !CODIGOORC = CheckOut.dadosorc.Recordset!Codigo
                                    !CODCAIXA = CodOperadorCaixa
                                    !objetoCAIXA = cCodCaixa
                                    !controlecx = CheckOut.vCodigoControleCX
                                    .Update
                                End With
                       GeraCartao
                ElseIf data5.Recordset!Destino = "Cheques Recebidos" Then
                        DoEvents
                        data6.RecordSource = "select * from caixa where codigo=null"
                        data6.Refresh
                        With data6.Recordset
                            .AddNew
                            !descricao = "Orçamento Nº " & CheckOut.dadosorc.Recordset!Codigo
                            !TIPO = "Entrada"
                            !conta = data5.Recordset!forma
                            !Data = Date
                            !inicio = "P"
                            !valor = data5.Recordset!valor
                            !LOJA = Form1.lojaAtual.Recordset!Codigo
                            !CODIGOORC = CheckOut.dadosorc.Recordset!Codigo
                            !CODCAIXA = CodOperadorCaixa
                            !objetoCAIXA = CODCAIXA
                            !controlecx = CheckOut.vCodigoControleCX
                            .Update
                        End With
                        CHEQUES.RecordSource = "Select * from cheques where numero=null"
                        CHEQUES.Refresh
                        historico.Refresh
                        With CHEQUES.Recordset
                            ChequesOrc.datPrimaryrs.RecordSource = "select * from chequesorcamento where orc='" & CheckOut.dadosorc.Recordset!Codigo & "' and controle ='" & data5.Recordset!controle & "'"
                            ChequesOrc.datPrimaryrs.Refresh
                            data7.Recordset.MoveFirst
                            While Not data7.Recordset.EOF
                                 If data7.Recordset!controle = data5.Recordset!controle Then
                                    .AddNew
                                    !numero = CheckOut.dadosorc.Recordset!Codigo
                                    !orc = ChequesOrc.datPrimaryrs.Recordset!orc
                                    !parcela = ChequesOrc.datPrimaryrs.Recordset!parcela
                                    !depositar = data7.Recordset!Data
                                    !emissao = Date
                                    !codcliente = IIf(Len(Trim(CheckOut.txCodCliente)) = 0, 0, CheckOut.txCodCliente)
                                    !NomeCliente = IIf(Len(Trim(CheckOut.dcCliente)) = 0, 0, CheckOut.dcCliente)
                                    !valor = data7.Recordset!valor
                                    !Banco = ChequesOrc.datPrimaryrs.Recordset!Banco
                                    !conta = ChequesOrc.datPrimaryrs.Recordset!conta
                                    !agencia1 = ChequesOrc.datPrimaryrs.Recordset!agencia1
                                    !numerocheque = ChequesOrc.datPrimaryrs.Recordset!numerocheque
                                    !CODSITUACAO = "0"
                                    !Situacao = "A DEPOSITAR"
                                    !DATAMOV = data7.Recordset!Data
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    CHEQUES.Recordset.Update
                                    nChaveCheque = !chaveid
                                    With historico.Recordset
                                        .AddNew
                                        !Num = nChaveCheque
                                        !codsituacao1 = "0"
                                        !nomesituacao = "A Depositar"
                                        !Data = data7.Recordset!Data
                                        !valor = ChequesOrc.datPrimaryrs.Recordset!valor
                                        .Update
                                    End With
                                    ChequesOrc.datPrimaryrs.Recordset.MoveNext
                                End If
                                data7.Recordset.MoveNext
                           Wend
                        End With
                                
                ElseIf data5.Recordset!Destino = "Caixa" Then
                       DoEvents
                       data7.Recordset.MoveFirst
                       While Not data7.Recordset.EOF
                             If data7.Recordset!Data = Date And data7.Recordset!controle = data5.Recordset!controle Then
                                nValor = data7.Recordset!valor
                                data6.RecordSource = "select * from caixa where codigo=null"
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Orçamento Nº " & CheckOut.dadosorc.Recordset!Codigo
                                    !TIPO = "Entrada"
                                    !inicio = "P"
                                    !conta = data5.Recordset!forma
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !Data = data7.Recordset!Data
                                    !valor = nValor
                                    !CODIGOORC = CheckOut.dadosorc.Recordset!Codigo
                                    !CODCAIXA = CodOperadorCaixa
                                    !objetoCAIXA = cCodCaixa
                                    !controlecx = CheckOut.vCodigoControleCX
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
          nRet = AtualizaEstoque()
  End With

dbcombo1 = cNomeCli

CheckOut.dadosorc.Recordset.Update

FechaVenda = True

Exit Function
UpdateErr:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Function
Function AutorizaVenda(nCodigoCliente As Long, cNomeCliente As String, nValorLimite As Currency, nNumeroVenda As Long) As Boolean
On Error GoTo errroAutoriza

Dim bControlaLimite As Boolean: Dim bControlaAtraso As Boolean
bControlaLimite = IIf(IsNull(Form1.lojaAtual.Recordset!ControleLimiteCredito), False, Form1.lojaAtual.Recordset!ControleLimiteCredito)
bControlaAtraso = IIf(IsNull(Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso), False, Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso)
If bControlaLimite Or bControlaAtraso Then
   Dim nValorVendaDuplicata As Currency
        
    With data5.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                     If !Destino = "A Receber & Crediario" Then
                         nValorVendaDuplicata = IIf(IsNull(!valor), 0, !valor)
                     End If
                      .MoveNext
            Wend
         End If
    End With
        
    If Not bPodeLiberarVendaAcimaDoLimite Or nCodigoClienteVendaLiberada <> nCodigoCliente Then
       
        If Not bPodeLiberarVendaCredAtraso Then
            If nValorVendaDuplicata > 0 And bControlaAtraso And ValorEmAbertoDuplicata(nCodigoCliente, Form1.lojaAtual.Recordset!Codigo, True) > 0 Then
               Dim nCodigoUsuario As Integer
               MsgBox UCase("Existe(m) pelo menos uma duplicata em Atraso. " & vbCrLf & vbCrLf & "Esta venda somente poderá ser Autorizada mediante senha"), vbInformation, "Duplicatas em Atraso"
               naofaz = "S"
                
               nCodigoUsuario = FormularioIdentificarUsuario()
               
               If nCodigoUsuario = 0 Then Exit Function
               
               bPodeLiberarVendaCredAtraso = False
               If VerificaAcesso("VendaCredAtraso", nCodigoUsuario) > 0 Then
                  nRet = Auditar("Venda Crediario em Atraso", "Autorizacao Dado pelo usuario:" & CheckOut.NomeUsuario(nCodigoUsuario) & " - Vda. No.:" & nNumeroVenda)
                  bPodeLiberarVendaCredAtraso = True
                  
               Else
                  MsgBox UCase("Usuário não possui permissão para autorizar esta operação"), vbInformation
               End If
               If Not bPodeLiberarVendaCredAtraso Then
                  Exit Function
               End If
            End If
        End If
        
        If nValorVendaDuplicata > 0 And bControlaLimite Then
           If nValorVendaDuplicata + ValorEmAbertoDuplicata(nCodigoCliente, Form1.lojaAtual.Recordset!Codigo) > nValorLimite Then
              MsgBox "O LIMITE DE COMPRA SERÁ ULTRAPASSADO" & vbCrLf & vbCrLf & "caso está venda sejá realizada. Favor Verificar o extrato do cliente", vbInformation
              naofaz = "S"
              ChamaExtratoNoFechamento CStr(nCodigoCliente), cNomeCliente, nValorLimite
              'ConsultaDuplicatas.Txtfields(2).Text = Txtfields(2)
              'ConsultaDuplicatas.nome = dbcombo1
              'ConsultaDuplicatas.bPodeTentarLiberar = True
              'ConsultaDuplicatas.nLimiteTotal = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
              'ConsultaDuplicatas.Show 1
              If nCodigoClienteVendaLiberada = 0 Then Exit Function
              
              If VerificaAcesso("VendaCredAtraso", nCodigoClienteVendaLiberada) = 0 Then
                 bPodeLiberarVendaAcimaDoLimite = True
                 MsgBox "Você não possui autorização para liberar esta operação", vbInformation, Me.Caption
              Else
                 bPodeLiberarVendaAcimaDoLimite = True
              End If
              If Not bPodeLiberarVendaAcimaDoLimite Then
                 Exit Function
              End If
           End If
        End If
    End If
End If

AutorizaVenda = True

Exit Function
errroAutoriza:
MsgBox Err.Description


End Function

Function AtualizaEstoque() As Integer
On Error GoTo eorirk
        DoEvents
        nValorDesconto = 0
        nPercDesconto = 0
        If Len(Trim(totalbruto2)) > 0 Then
           If Len(Trim(DescNota)) > 0 Then
              DescNota = CCur(totalbruto2) + CCur(DescNota)
           Else
              DescNota = CCur(totalbruto2)
           End If
        End If
        
        If Len(Trim(DescNota)) > 0 Then
           If IsNumeric(DescNota) Then
              nValorDesconto = CCur(DescNota)
              nPercDesconto = (100 * nValorDesconto) / (CCur(totalmov) + CCur(DescNota))
           End If
        End If
        DoEvents
        dadosmov.Refresh
        itensmoviestoque.Refresh
        With dadosmov.Recordset
             .AddNew
             !codmov = "2"
             !nomemov = "Saida por Venda"
             !tipomov = "S"
             !Data = Date
             !valor = totalmov
             !feito = "S"
             !LOJA = Form1.lojaAtual.Recordset!Codigo
             !codigovenda = Val(CheckOut.NumeroVenda)
             .Update
             nCodigoMovEstoque = !Codigo
        End With
        
        With CheckOut.itensorc.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                         If nPercDesconto = 0 Then
                            !liquido = !Total
                         Else
                            nLiquido = !Total - (!Total * nPercDesconto) / 100
                            !liquido = nLiquido
                         End If
                         !custo = !custo * !quantidade
                         .Update
                         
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
                                    !estoqueinicial = -nQuantMov
                                 Else
                                    !estoqueinicial = !estoqueinicial - nQuantMov
                                 End If
                                 .Update
                                 With itensmoviestoque.Recordset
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
                                      !LOJA = Form1.lojaAtual.Recordset!Codigo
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
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Function

Sub GeraCartao()
On Error GoTo dkdfkj

cartoes.Refresh
With cartoes.Recordset
              dadoscartao.RecordSource = "select max(codigovenda) as expr1 from vendascartao"
              dadoscartao.Refresh
              dadoscartao.Recordset.MoveFirst
              If IsNull(dadoscartao.Recordset!EXPR1) Then
                 nCodigoVenda = 1
              Else
                 nCodigoVenda = dadoscartao.Recordset!EXPR1 + 1
              End If
              dadoscartao.RecordSource = "select * from vendascartao where codigovenda=null"
              dadoscartao.Refresh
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
                    
                    With dadoscartao.Recordset
                         .AddNew

                         !codigovenda = nCodigoVenda
                         !doc = CheckOut.NumeroVenda
                         !emissao = Date
                         !nomecartao = cartoes.Recordset!nome
                         !codigocartao = data5.Recordset!Cartao
                         !NumerodeParcelas = nTotalParcelas
                         !valornominal = Truncamento(data5.Recordset!valor)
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
                    nParcelaNominal = Truncamento(CCur(data5.Recordset!valor) / nTotPar)
                    dDataBase = Date
                    nDiasInt = cartoes.Recordset!intervalo
                    
                    data7.Recordset.MoveFirst
                    dtparcelas.Refresh
                    
                    While Not data7.Recordset.EOF
                          If data7.Recordset!controle = data5.Recordset!controle Then
                          With dtparcelas.Recordset
                                .AddNew
                                !codigovenda = nCodigoVenda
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
                                !credito = Truncamento(nParcelaNominal - nParcelaNominal * Val(nPerc) / 100)
                                .Update
                                nDiasInt = nDiasInt + cartoes.Recordset!intervalo
                                
                          End With
                           
                          nParcela = nParcela + 1
                          End If
                          data7.Recordset.MoveNext
                    Wend
                 End If
              End If
         End With
Exit Sub
dkdfkj:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Sub

Private Sub TOTALVENDA_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   RecarregarFormDeForma = 0
   Unload Me
End If

End Sub

Private Sub VALORVENDA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
       RecarregarFormDeForma = 0
       Unload Me
    End If
End Sub

Function ChamaExtratoNoFechamento(cCodCliente As String, cNomeClienteExtrato As String, nLimiteTotal As Currency)
On Error GoTo askjakska
    ConsultaDuplicatas.nNumeroVendaLiberar = CheckOut.NumeroVenda
    ConsultaDuplicatas.nCodigoClienteLiberar = CheckOut.txCodCliente
    ConsultaDuplicatas.txtfields(2).Text = cCodCliente
    ConsultaDuplicatas.nome = cNomeClienteExtrato
    ConsultaDuplicatas.bPodeTentarLiberar = True
    ConsultaDuplicatas.cForm = "Checkout"
    ConsultaDuplicatas.nLimiteTotal = nLimiteTotal 'IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
    ConsultaDuplicatas.Show 1
    
    Exit Function
askjakska:
    MsgBox Err.Description
End Function


Function ValorEmAbertoDuplicata(nCodigoCliente As Long, nLojaAtual As Integer, Optional bAtraso As Boolean) As Currency

On Error GoTo sdkjskdsk
        
        Dim nValorDuplicata As Currency
        DATA8.RecordSource = "select * from areceber where codcliente='" & nCodigoCliente & "' and loja=" & nLojaAtual & " and situacao <>'Q'" & IIf(bAtraso, "and datediff(d,dataresto,getdate())>0", "")
        DATA8.Refresh
 
        With DATA8.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                 
                           nValorDuplicata = nValorDuplicata + IIf(IsNull(!valorrestante), 0, !valorrestante)
                           .MoveNext
                           
                 Wend
              End If
        End With
        
        ValorEmAbertoDuplicata = nValorDuplicata
        
Exit Function
sdkjskdsk:
MsgBox Err.Description
Resume Next
        
End Function

 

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
             !Destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Incluir_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista)
On Error GoTo kdjskjsd

        With data7.Recordset
             .AddNew
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !Destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
        
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub
Private Sub Incluir_cheque(ByVal cOrc, ByVal nParcela, ByVal dEmisao, ByVal dDepositar, ByVal nValor, ByVal cNomeCliente, ByVal cTitular, ByVal cCPFCliente, ByVal cCPFtitular, ByVal cCodCliente, ByVal cControle)
On Error GoTo skdjskj

          With ChequesOrc.datPrimaryrs.Recordset
               .AddNew
               
               
               !orc = cOrc & "-" & cControle
               !parcela = nParcela
               !depositar = dEmisao
               !depositar = dDepositar
               !valor = nValor
               !NomeCliente = cNomeCliente
               !titular = cTitular
               !cpftitular = cCPFCliente
               !cpfcliente = cCPFtitular
               !codcliente = cCodCliente
               !controle = cControle
               .Update
           End With
Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub

