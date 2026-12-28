VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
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
      Left            =   6855
      TabIndex        =   22
      Top             =   4350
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
      TabIndex        =   19
      Top             =   7170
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
      Left            =   5805
      TabIndex        =   9
      Top             =   1560
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   1138
      _Version        =   393216
      PromptInclude   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox TOTALVENDA 
      Height          =   840
      Left            =   3870
      TabIndex        =   5
      Top             =   3225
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
      Left            =   4230
      Top             =   3540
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      TabIndex        =   15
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
      TabIndex        =   17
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
      Height          =   2295
      Left            =   3540
      TabIndex        =   13
      Top             =   4710
      Width           =   4050
      _ExtentX        =   7144
      _ExtentY        =   4048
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
      Height          =   2295
      Left            =   345
      TabIndex        =   14
      Top             =   4695
      Width           =   3195
      _ExtentX        =   5636
      _ExtentY        =   4048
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
      Left            =   4125
      Top             =   3570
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   345
      Left            =   4950
      Top             =   3615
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
   Begin MSAdodcLib.Adodc dadosmov 
      Height          =   345
      Left            =   5310
      Top             =   3600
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   5475
      Top             =   3525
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   5190
      Top             =   3465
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   4425
      Top             =   3435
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   4710
      Top             =   3465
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
   Begin MSAdodcLib.Adodc dtparcelas 
      Height          =   345
      Left            =   3930
      Top             =   3480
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
      Height          =   345
      Left            =   4470
      Top             =   3495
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
   Begin MSAdodcLib.Adodc cartaoes 
      Height          =   345
      Left            =   3990
      Top             =   3615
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
   Begin MSAdodcLib.Adodc data6 
      Height          =   345
      Left            =   4440
      Top             =   3600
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   4665
      Top             =   3420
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   345
      Left            =   4200
      Top             =   3615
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   4275
      Top             =   3600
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   3870
      Top             =   3450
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
   Begin MSAdodcLib.Adodc adoBaixaRec 
      Height          =   345
      Left            =   4470
      Top             =   3615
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   4590
      Top             =   3495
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   5025
      Top             =   3405
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   345
      Left            =   3915
      Top             =   3510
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   315
      TabIndex        =   12
      Top             =   4320
      Width           =   3200
   End
   Begin MSAdodcLib.Adodc adoCaixas 
      Height          =   345
      Left            =   5190
      Top             =   3495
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Left            =   4710
      Top             =   3615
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
   Begin VB.TextBox txfoco 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   6720
      TabIndex        =   21
      Top             =   7560
      Width           =   255
   End
   Begin MSAdodcLib.Adodc data4 
      Height          =   345
      Left            =   3900
      Top             =   5445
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
   Begin MSMask.MaskEdBox PERCDESCONTO 
      Height          =   645
      Left            =   4365
      TabIndex        =   8
      Top             =   1560
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   1138
      _Version        =   393216
      PromptInclude   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox VAL_ACRESCIMO 
      Height          =   645
      Left            =   5805
      TabIndex        =   11
      Top             =   2250
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   1138
      _Version        =   393216
      PromptInclude   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox PERC_ACRESCIMO 
      Height          =   645
      Left            =   4365
      TabIndex        =   10
      Top             =   2250
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   1138
      _Version        =   393216
      PromptInclude   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   " "
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Acréscimo"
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
      TabIndex        =   25
      Top             =   2325
      Width           =   2325
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "%"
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
      Left            =   3900
      TabIndex        =   24
      Top             =   2325
      Width           =   390
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "%"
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
      Left            =   3900
      TabIndex        =   23
      Top             =   1620
      Width           =   390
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
      TabIndex        =   20
      Top             =   4335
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
      TabIndex        =   18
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
      TabIndex        =   16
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
      Left            =   255
      TabIndex        =   4
      Top             =   3180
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
      Height          =   1095
      Left            =   -90
      TabIndex        =   6
      Top             =   3105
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
Public nCodigoClienteVendaLiberada As Long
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
Function ExcluirFormaPagamento(Optional bConfirma As Boolean) As Boolean
On Error GoTo skdjsk

With data5.Recordset
     If .AbsolutePosition > 0 Then
        If IIf(IsNull(!Impresso_ECF), "", !Impresso_ECF) = "S" Then
            MsgBox "A Forma de Pagamento Não pode ser excluida. Ela Ja foi impressa no Cupom Fiscal", vbExclamation, "Exclusão de Forma de Pagamento"
        Else
            If Not bConfirma Then
               If MsgBox("Confirma a exclusão da Forma de Pagamento << " & !GRUPOFORMA & " >> ?", vbQuestion + vbYesNo, "Exclusão de Forma de Pagamento") = vbNo Then
                  Exit Function
               End If
            End If
            
               If Not IsNull(!dias) Then
                  Dim nValorAcrescimo As Currency
                  nValorAcrescimo = CCur(!dias)
                  VAL_ACRESCIMO = CCur(VAL_ACRESCIMO) - nValorAcrescimo
                  PERC_ACRESCIMO = "0"
                  TOTALVENDA = CCur(Truncamento(CheckOut.Total)) - CCur(DESCONTO) + CCur(VAL_ACRESCIMO)
                  codpg.Visible = True
                  grdDataGrid.Visible = True
                  codpg.SetFocus
                  
               End If
               .Delete
               .MoveNext
            
        End If
     End If
End With

ExcluirFormaPagamento = True
Exit Function
skdjsk:
MsgBox Err.Description


End Function
Private Sub CODPG_GotFocus()

grdDataGrid_GotFocus

codpg.SelStart = 0
codpg.SelLength = Len(codpg)


End Sub
 
Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
 
   With data11.Recordset
         
        data11.Recordset.MoveFirst
        If codpg Like "*#*" Then
           data11.Recordset.Find ("codigo=" & codpg)
        Else
           data11.Recordset.Find ("descricao='" & codpg & "'")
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

If CCur(VALORVENDA) <= 0 Then
   MsgBox "Não é possivel fechar a venda com valores negativos ou zerado", vbExclamation
   Exit Sub
End If

If Not Command1.Enabled Then Exit Sub
    
If data5.Recordset.RecordCount > 0 And RecarregarFormDeForma = 1 Then



    If Trim(CheckOut.txCodCliente) <> "0" Then
       CheckOut.Cliente.RecordSource = "select * from clientes where codigo=" & CheckOut.txCodCliente & " and loja IN (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, CheckOut.Cliente.ConnectionString) & " )"
       CheckOut.Cliente.Refresh
       If Not AutorizaVenda(CheckOut.txCodCliente, CheckOut.dcCliente, IIf(IsNull(CheckOut.Cliente.Recordset!limite), 0, CheckOut.Cliente.Recordset!limite), CheckOut.NumeroVenda) Then Exit Sub
    End If
    Command1.Enabled = False
    CheckOut.bVendaFinalizada = True
    CheckOut.BloqueiaCampos False
    txfoco.SetFocus
    BlockInput (True)
    
    If Not CheckOut.Image2.Visible Then
        
       Dim cDadosCartao As String
       If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
          If Len(Trim(CheckOut.cRetornoCartaoFidelidade("Dependente"))) > 0 Then
             cDadosCartao = "DEPENDENTE :" & CheckOut.cRetornoCartaoFidelidade("Dependente")
          End If
       End If
       bRetornoCupom = FinalizaNota(IIf(IsNumeric(CheckOut.txCodCliente), Val(CheckOut.txCodCliente), 0), Form1.lojaAtual.Recordset!Codigo, cDadosCartao)
       If Not bRetornoCupom Then
          BlockInput False
          Command1.Enabled = True
          CheckOut.bVendaFinalizada = False
          Exit Sub
       End If
    End If
    
    If bRetornoCupom Then
       
       If FechaVenda Then
          bPodeLiberarVendaCredAtraso = False
          bPodeLiberarVendaAcimaDoLimite = False
          CheckOut_RegistrarNotaEmEdicao 0, "0"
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
Private Function FinalizaNota(Optional nCodigoCliente As Long, Optional nLoja As Integer, Optional cDadosCartao As String) As Boolean
On Error GoTo skjdskj
If CheckOut.Command5.Caption = "+" Then
   
   nRetCupom = FinalizaCupomFiscal(nCodigoCliente, nLoja, cDadosCartao)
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

Private Sub FinalizaOrcamento(Optional nCodigoCliente As Long, Optional bReimprimir As Boolean)
On Error GoTo skdjskdjsk
    Dim cTipoImpressora As String
    Dim bNotaFiado As Boolean
    
     adoCaixas.RecordSource = "SELECT* FROM caixas WHERE codigo = " & cCodCaixa & "AND Loja=" & Form1.lojaAtual.Recordset!Codigo
    adoCaixas.Refresh
    With adoCaixas.Recordset
        If .RecordCount > 0 Then
            cTipoImpressora = IIf(IsNull(!ImpressoraNaoFiscal), "", !ImpressoraNaoFiscal)
        End If
    End With
    Open CheckOut.vPortaImpressao For Output As #1

    Print #1, "------------------------------------------------"
    If CCur(DESCONTO) > 0 Or CCur(VAL_ACRESCIMO) > 0 Then
       Print #1, Padl("VALOR BRUTO   : R$ " & Format(VALORVENDA, "###0.00"), 47, " ")
       If CCur(DESCONTO) > 0 Then
           Print #1, Padl("DESCONTO      : R$ " & Format(DESCONTO, "###0.00"), 47, " ")
       End If
       
       If CCur(VAL_ACRESCIMO) > 0 Then
           Print #1, Padl("ACRESCIMO     : R$ " & Format(VAL_ACRESCIMO, "###0.00"), 47, " ")
       End If
       
    End If
       Print #1, Padl("VALOR DA VENDA: R$ " & Format(TOTALVENDA, "###0.00"), 47, " ")
    Print #1, "------------------------------------------------"
    Print #1, "FORMA DE PAGAMENTO"
    With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                Print #1, Padl(!GRUPOFORMA & " - R$ " & Format(!valor, "###0.00"), 47, " ")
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
    
    
    If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
        Print #1, TextoCartaoFidelidade(CheckOut.dcCliente, CDbl(CheckOut.NumeroVenda.Caption), CheckOut.cRetornoCartaoFidelidade)
    End If

    If nCodigoCliente > 0 And nCodigoCliente <> IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao) Then
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, "------------------------------------------------"
        Print #1, "" & CheckOut.txCodCliente & "-" & CheckOut.dcCliente
        Set clDadosCliente = CheckOut.DadosCliente(CDbl(CheckOut.txCodCliente), Form1.lojaAtual.Recordset!Codigo)
        Print #1, "Nro.Venda: " & CheckOut.NumeroVenda
        Print #1, "CPF      : " & clDadosCliente(6) & "    RG: " & clDadosCliente(7)
        Print #1, "Vendedor : " & CheckOut.dcVendedor.BoundText & " - " & CheckOut.dcVendedor
        Print #1, "Data/Hora: " & Date & " " & Time
        With data7.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           Dim bImprimirCabecalho As Boolean
           While Not .EOF
                If !destino = "A Receber & Crediario" Then
                   bNotaFiado = True
                    If Not bImprimirCabecalho Then
                        Print #1, "------------------------------------------------"
                        Print #1, "DESDOBRAMENTO DAS PARCELAS"
                        Print #1, "------------------------------------------------"
                        bImprimirCabecalho = True
                    End If
                    Print #1, !parcela & "o Vencto " & Format(!Data, "dd/mm/yyyy") & " - Valor: R$ " & Format(!valor, "##,##0.00")
                End If
                .MoveNext
           Wend
        End If
        
    End With
    End If
    If cTipoImpressora <> "Sweda" Then
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
    End If
    
    Printer.EndDoc
    
    Close #1
    
    If cTipoImpressora = "Sweda" Then
        Printer.Print "."
        Printer.EndDoc
    End If
        
    If Not bReimprimir And bNotaFiado Then
        
        FinalizaOrcamento nCodigoCliente, True

    End If
    
Exit Sub
skdjskdjsk:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Sub
Function FinalizaCupomFiscal(Optional nCodigoCliente As Long, Optional nLoja As Integer, Optional cDadosCartao As String) As Integer
On Error GoTo djskjdsk
nRetornoFinalizacao = 1
   
    If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        
        Dim nRetControleCupomFiscal As Boolean
        
        If VerSeAImpressoraBematechEstaLigada Then
            BlockInput False
            If FinalizaCupomFiscalBematech(nCodigoCliente, nLoja, cDadosCartao) <> 1 Then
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
           
    ElseIf vECF = "SWEDA MFD STxxxx" Then
           
           'If Not VerSeAImpressoraSweedaEstaLigada() Then
           '   BlockInput (False)
           '   MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
           '   FinalizaCupomFiscal = 0
           '   BlockInput (True)
           '   Exit Function
           'Else
                If FinalizaCupomFiscalSweda(nCodigoCliente, nLoja, cDadosCartao) <> 1 Then
                   BlockInput (False)
                   MsgBox "Não foi possivel finalizar o cupom fiscal", vbExclamation
                   FinalizaCupomFiscal = 0
                   BlockInput (True)
                   Exit Function
                End If
           'End If
    
    ElseIf vECF = "Corisco" Then
    
    End If
 
    FinalizaCupomFiscal = 1

Exit Function
djskjdsk:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)

End Function

Function FinalizaCupomFiscalBematech(Optional nCodigoCliente As Long, Optional nLoja As Integer, Optional cDadosCartao As String) As Integer
On Error GoTo kdjfdkjk
    
    Dim vControleCupomFiscal As Boolean
    Dim nCodigoVenda As Long
    Dim bImprimirCNVF  As Boolean
    vControleCupomFiscal = False
    nValorDinheiro = 0
    nRetorno = 1
    
    If data5.Recordset.RecordCount > 0 Then
       data5.Recordset.MoveFirst
       nCodigoVenda = data5.Recordset.Fields("codigo").Value
       While Not data5.Recordset.EOF
           If data5.Recordset!Forma = "1.1" Then
              nValorDinheiro = nValorDinheiro + data5.Recordset!valor
           Else
              nValorRecebido = data5.Recordset!valor
           End If
           data5.Recordset.MoveNext
       Wend
       
       If CheckOut.cRetornoCartaoFidelidade.Count = 0 Then
          cMensagemFechamento = PadC(IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "AUTOMAÇÃO DINNAMUS-DTI", Trim(Form1.lojaAtual.Recordset!mensagem)), "24") & vbCrLf
       End If
       cMensagemFechamento = cMensagemFechamento & "Venda N. " & IIf(Len(Trim(CheckOut.NumeroVenda.Caption)) <= 0, " ", CheckOut.NumeroVenda.Caption) & " - Responsável:" & vNomeUsuario & vbCrLf
       If nCodigoCliente > 0 And CheckOut.cRetornoCartaoFidelidade.Count = 0 Then
          Dim clDadosCliente As New Collection
          Set clDadosCliente = CheckOut.DadosCliente(nCodigoCliente, nLoja)
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
          cMensagemFechamento = cMensagemFechamento & Trim(Str(nCodigoCliente)) & " " & clDadosCliente.Item(1) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "CPF     : " & clDadosCliente(6) & "    RG: " & clDadosCliente(7) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Endereço: " & clDadosCliente(2) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Bairro  : " & clDadosCliente(3) & "    Cidade: " & clDadosCliente(4) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
       End If
       
       
       If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
          cMensagemFechamento = cMensagemFechamento & TextoCartaoFidelidade(CheckOut.dcCliente, CDbl(CheckOut.NumeroVenda.Caption), CheckOut.cRetornoCartaoFidelidade)
       End If
       
       'cMensagemFechamento = cMensagemFechamento & PadC(">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", 24)
 
       
       nAcrescimoNota = FormatarNumero(IIf(Len(Trim(VAL_ACRESCIMO)) = 0, "0.00", VAL_ACRESCIMO))
       
       nDescontoNota = FormatarNumero(IIf(Len(Trim(DESCONTO)) = 0, "0.00", DESCONTO))
       
       nValorPago = FormatarNumero(IIf(Len(Trim(MaskEdBox1)) = 0, "0", MaskEdBox1))
       Dim nValorAcresDesc As Currency
       If nValorDinheiro = CCur(TOTALVENDA) Then ' Venda Avista
           While vControleCupomFiscal = False
                 
                 
                 If nAcrescimoNota > nDescontoNota Then
                    nValorAcresDesc = FormatarNumero(CCur(FormatarNumeroPadraoRegional(CStr(nAcrescimoNota)) - FormatarNumeroPadraoRegional(CStr(nDescontoNota))))
                    RetornoBematech = Bematech_FI_FechaCupom("DINHEIRO", "A", "$", nDescontoNota, nValorPago, cMensagemFechamento)
                 Else
                     nValorAcresDesc = FormatarNumero(CCur(nDescontoNota) - CCur(nAcrescimoNota))
                     RetornoBematech = Bematech_FI_FechaCupom("DINHEIRO", "D", "$", nDescontoNota, nValorPago, cMensagemFechamento)
                 End If
                 
                 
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
                
                 If CCur(nAcrescimoNota) > CCur(nDescontoNota) Then
                    nValorAcresDesc = FormatarNumero(CCur(FormatarNumeroPadraoRegional(CStr(nAcrescimoNota)) - FormatarNumeroPadraoRegional(CStr(nDescontoNota))))
                    RetornoBematech = Bematech_FI_IniciaFechamentoCupom("A", "$", nValorAcresDesc)
                 Else
                    nValorAcresDesc = FormatarNumero(CCur(FormatarNumeroPadraoRegional(CStr(nDescontoNota)) - FormatarNumeroPadraoRegional(CStr(nAcrescimoNota))))
                    ' nValorAcresDesc = FormatarNumero(CCur(nDescontoNota) - CCur(nAcrescimoNota))
                     RetornoBematech = Bematech_FI_IniciaFechamentoCupom("D", "$", nValorAcresDesc)
                 End If
                 
                 'RetornoBematech = Bematech_FI_IniciaFechamentoCupom("D", "$", nValorAcresDesc)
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
                      If IIf(IsNull(data5.Recordset!usarcnfv), False, data5.Recordset!usarcnfv) Then
                         bImprimirCNVF = True
                     End If
                    
                    If vTEF = "S" Then 'Venda TEF
                       nValorVendaTEF = data5.Recordset!valor
                       cNomeFormaDePagamentoTEF = data5.Recordset!GRUPOFORMA
                       BlockInput False
                       If Not PrepararVendaTEF(cNumeroVenda, nValorVendaTEF, cNomeFormaDePagamentoTEF, CStr(cMensagemFechamento)) Then Exit Function
                       BlockInput True
                       bVendaTEF = True
                       
                    Else
                        While vControleCupomFiscal = False
                              If IsNull(data5.Recordset!Impresso_ECF) Then
                                 nrat5 = tiraVirgula(CStr(Format(data5.Recordset!valor, "###,###.00")))
                                 nrat6 = FormatarNumero(data5.Recordset!valor)
                                 RetornoBematech = Bematech_FI_EfetuaFormaPagamento(Left(data5.Recordset!GRUPOFORMA, 16), FormatarNumero(data5.Recordset!valor))
                                 If bImprimirCNVF Then
                                     cFormaCNFV = data5.Recordset!GRUPOFORMA
                                     nValorCNFV = data5.Recordset!valor
                                 End If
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
    
        If bImprimirCNVF Then
            Bematech_ImprimirCNFV CStr(cNumeroCupomFiscalECF), nCodigoVenda, CStr(cFormaCNFV), CCur(nValorCNFV), cDadosCartao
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
On Error GoTo DKFJDKJ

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

DKFJDKJ:
MsgBox Err.Description

End Function
Function FinalizaCupomFiscalDaruma(Optional nCodigoCliente As Long, Optional nLoja As Integer) As Integer
On Error GoTo kdjfdkjk
Dim vControleCupomFiscal As Boolean
nValorDinheiro = 0
nRetorno = 1

     If data5.Recordset.RecordCount > 0 Then
        
        data5.Recordset.MoveFirst
        While Not data5.Recordset.EOF
                  
                  If data5.Recordset!Forma = "1.1" Then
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
        
        If nCodigoCliente > 0 And CheckOut.cRetornoCartaoFidelidade.Count = 0 Then
          Dim clDadosCliente As New Collection
          Set clDadosCliente = CheckOut.DadosCliente(nCodigoCliente, nLoja)
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
          cMensagemFechamento = cMensagemFechamento & Trim(Str(nCodigoCliente)) & " " & clDadosCliente.Item(1) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "CPF     : " & clDadosCliente(6) & "    RG: " & clDadosCliente(7) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Endereço: " & clDadosCliente(2) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Bairro  : " & clDadosCliente(3) & "    Cidade: " & clDadosCliente(4) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
        End If
        
        If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
           cMensagemFechamento = cMensagemFechamento & TextoCartaoFidelidade(CheckOut.dcCliente, CDbl(CheckOut.NumeroVenda.Caption), CheckOut.cRetornoCartaoFidelidade)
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
                  BlockInput (True)
                  Exit Function
               Else
                  BlockInput (True)
                  vControleCupomFiscal = False
                  While Not vControleCupomFiscal
                        nRet = Daruma_FI_IniciaFechamentoCupom("D", "$", nDescontoNota)
                        If nRet <> 1 Then
                           BlockInput (False)
                           If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                              FinalizaCupomFiscalDaruma = 0
                              BlockInput (True)
                              Daruma_FI_CancelaCupom
                              Exit Function
                           End If
                        Else
                            vControleCupomFiscal = True
                        End If
                  Wend
               End If
               Dim vTEF  As String
               Dim nValorVendaTEF As Currency
               Dim cNomeFormaDePagamentoTEF  As String
               Dim cNumeroVenda As String
               Dim bVendaTEF As Boolean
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
                               cNomeFormaDePagamentoTEF = data5.Recordset!GRUPOFORMA
                               BlockInput False
                               If Not PrepararVendaTEF(cNumeroVenda, nValorVendaTEF, cNomeFormaDePagamentoTEF, CStr(cMensagemFechamento)) Then Exit Function
                               BlockInput True
                               bVendaTEF = True
                               
                            Else
                                While vControleCupomFiscal = False
                                        If IsNull(data5.Recordset!Impresso_ECF) Then
                                            nRet = Daruma_FI_EfetuaFormaPagamento(data5.Recordset!GRUPOFORMA, FormatarNumero(data5.Recordset!valor))
                                            If nRet <> 1 Then
                                                BlockInput (False)
                                                If MsgBox("Não foi possivel finalizar o CUPOM FISCAL (" & vRetorno & "). Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                                                   BlockInput (True)
                                                   vControleCupomFiscal = True
                                                   FinalizaCupomFiscalDaruma = 0
                                                   Exit Function
                                                End If
                                                BlockInput (True)
                                            Else
                                                vControleCupomFiscal = True
                                                data5.Recordset!Impresso_ECF = "S"
                                                .Update
                                            End If
                                        End If
                                Wend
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
Function FinalizaCupomFiscalSweda(Optional nCodigoCliente As Long, Optional nLoja As Integer, Optional cDadosCartao As String) As Integer
On Error GoTo kdjfdkjk
Dim vControleCupomFiscal As Boolean
Dim nCodigoVenda As Long
Dim bImprimirCNVF  As Boolean
nValorDinheiro = 0
nRetorno = 1

     If data5.Recordset.RecordCount > 0 Then
        
        data5.Recordset.MoveFirst
        nCodigoVenda = data5.Recordset.Fields("codigo").Value
        While Not data5.Recordset.EOF
                  
                  If data5.Recordset!Forma = "1.1" Then
                     nValorDinheiro = nValorDinheiro + data5.Recordset!valor
                  Else
                     nValorRecebido = data5.Recordset!valor
                  End If
               
               data5.Recordset.MoveNext
        Wend
        nDescontoNota = FormatarNumero(IIf(Len(Trim(DESCONTO)) = 0, "0.00", DESCONTO))
        nValorPago = FormatarNumero(IIf(Len(Trim(MaskEdBox1)) = 0, "0", MaskEdBox1))
        
        cNumeroCupomFiscalECF = Space(6)
        
        i = ECF_NumeroCupom(cNumeroCupomFiscalECF)
        
        cMensagemFechamento = "Caixa: " & CodOperadorCaixa & " - " & vNomeUsuarioCaixa & vbCrLf
        cMensagemFechamento = cMensagemFechamento & "Usuario: " & CodUsuario & " - " & vNomeUsuario & vbCrLf
        cMensagemFechamento = cMensagemFechamento & "Nota de Venda Nº " & Trim(IIf(Len(Trim(CheckOut.Operador.Caption)) > 0, CheckOut.NumeroVenda.Caption, "")) & vbCrLf
        
        If nCodigoCliente > 0 And CheckOut.cRetornoCartaoFidelidade.Count = 0 Then
          Dim clDadosCliente As New Collection
          Set clDadosCliente = CheckOut.DadosCliente(nCodigoCliente, nLoja)
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
          cMensagemFechamento = cMensagemFechamento & Trim(Str(nCodigoCliente)) & " " & clDadosCliente.Item(1) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "CPF     : " & clDadosCliente(6) & "    RG: " & clDadosCliente(7) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Endereço: " & clDadosCliente(2) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "Bairro  : " & clDadosCliente(3) & "    Cidade: " & clDadosCliente(4) & vbCrLf
          cMensagemFechamento = cMensagemFechamento & "------------------------------------------------" & vbCrLf
        End If
        
        If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
           cMensagemFechamento = cMensagemFechamento & TextoCartaoFidelidade(CheckOut.dcCliente, CDbl(CheckOut.NumeroVenda.Caption), CheckOut.cRetornoCartaoFidelidade)
        End If
         
         
        Dim nValorAcresDesc As Currency
        
        nAcrescimoNota = FormatarNumero(IIf(Len(Trim(VAL_ACRESCIMO)) = 0, "0.00", VAL_ACRESCIMO))
        
        
        cMensagemFechamento = cMensagemFechamento & IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", Trim(Form1.lojaAtual.Recordset!mensagem)) & vbCrLf & "------------------------------------------------"
        
        If nValorDinheiro = CCur(TOTALVENDA) Then ' Venda Avista
           BlockInput (False)
           '/If Not VerSeAImpressoraSweedaEstaLigada() Then
           '   MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
           '   FinalizaCupomFiscalSweda = 0
           '   BlockInput (True)
           '   Exit Function
           'Else
              BlockInput (True)
              
                 If CCur(nAcrescimoNota) > CCur(nDescontoNota) Then
                    nValorAcresDesc = FormatarNumero(CCur(FormatarNumeroPadraoRegional(CStr(nAcrescimoNota)) - FormatarNumeroPadraoRegional(CStr(nDescontoNota))))
                    'RetornoBematech = Bematech_FI_IniciaFechamentoCupom("A", "$", nValorAcresDesc)
                    nRet = ECF_FechaCupom("DINHEIRO", "A", "$", nValorAcresDesc, nValorPago, cMensagemFechamento)
                 Else
                    nValorAcresDesc = FormatarNumero(CCur(FormatarNumeroPadraoRegional(CStr(nDescontoNota)) - FormatarNumeroPadraoRegional(CStr(nAcrescimoNota))))
                    ' nValorAcresDesc = FormatarNumero(CCur(nDescontoNota) - CCur(nAcrescimoNota))
                    nRet = ECF_FechaCupom("DINHEIRO", "D", "$", nValorAcresDesc, nValorPago, cMensagemFechamento)
                     'RetornoBematech = Bematech_FI_IniciaFechamentoCupom("D", "$", nValorAcresDesc)
                 End If
              
              
              'nRet = ECF_FechaCupom("DINHEIRO", "D", "$", nDescontoNota, nValorPago, cMensagemFechamento)
              If nRet <> 1 Then
                 BlockInput (False)
                 FinalizaCupomFiscalSweda = 0
                 BlockInput (True)
                 Exit Function
              End If
           'End If
        Else
              BlockInput (False)
              'If Not VerSeAImpressoraSweedaEstaLigada() Then
              '    MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
              '    BlockInput (True)
              '    Exit Function
              ' Else
                  BlockInput (True)
                  vControleCupomFiscal = False
                  While Not vControleCupomFiscal
                        
                        If CCur(nAcrescimoNota) > CCur(nDescontoNota) Then
                           nValorAcresDesc = FormatarNumero(CCur(FormatarNumeroPadraoRegional(CStr(nAcrescimoNota)) - FormatarNumeroPadraoRegional(CStr(nDescontoNota))))
                           'RetornoBematech = Bematech_FI_IniciaFechamentoCupom("A", "$", nValorAcresDesc)
'                           nRet = ECF_FechaCupom("DINHEIRO", "A", "$", nValorAcresDesc, nValorPago, cMensagemFechamento)
                           nRet = ECF_IniciaFechamentoCupom("A", "$", nValorAcresDesc)
                        Else
                           nValorAcresDesc = FormatarNumero(CCur(FormatarNumeroPadraoRegional(CStr(nDescontoNota)) - FormatarNumeroPadraoRegional(CStr(nAcrescimoNota))))
                           ' nValorAcresDesc = FormatarNumero(CCur(nDescontoNota) - CCur(nAcrescimoNota))
                           'nRet = ECF_FechaCupom("DINHEIRO", "D", "$", nValorAcresDesc, nValorPago, cMensagemFechamento)
                           nRet = ECF_IniciaFechamentoCupom("D", "$", nValorAcresDesc)
                            'RetornoBematech = Bematech_FI_IniciaFechamentoCupom("D", "$", nValorAcresDesc)
                        End If
                        
                        
                        
                        
                        If nRet <> 1 Then
                           BlockInput (False)
                           If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                              FinalizaCupomFiscalSweda = 0
                              BlockInput (True)
                              ECF_CancelaCupomMFD "", "", ""
                              Exit Function
                           End If
                        Else
                            vControleCupomFiscal = True
                        End If
                  Wend
               'End If
               Dim vTEF  As String
               Dim nValorVendaTEF As Currency
               Dim cNomeFormaDePagamentoTEF  As String
               Dim cNumeroVenda As String
               Dim bVendaTEF As Boolean
               Dim cFormaCNFV As String
               Dim nValorCNFV As Currency
               With data5.Recordset
                    .MoveFirst
                    cNumeroVenda = CStr(data5.Recordset!Codigo)
                    Dim rstAdoConsulta As New ADODB.Recordset
                    While Not data5.Recordset.EOF
                              vTEF = ""
                              vControleCupomFiscal = False
                              If ControleTEF = "S" Then
                                  vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
                              Else
                                  vTEF = ""
                              End If
                              If IIf(IsNull(data5.Recordset!usarcnfv), False, data5.Recordset!usarcnfv) Then
                                 bImprimirCNVF = True
                              End If

                            If vTEF = "S" Then 'Venda TEF
                               
                               nValorVendaTEF = data5.Recordset!valor
                               cLetra = IIf(IsNull(data5.Recordset.Fields("letra").Value), "A", data5.Recordset.Fields("letra").Value)
                               Set rstAdoConsulta = CheckOut.dDao.GerarResultSet("SELECT * FROM CondicoesdeVenda WHERE (loja =" & RetornaCodigoLojaMatriz & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "'")
                                            
                                            
                                If rstAdoConsulta.RecordCount > 0 Then
                                    txtNomeForma = rstAdoConsulta!descricao
                                Else
                                    txtNomeForma = data5.Recordset!GRUPOFORMA
                                End If

                               
                               cNomeFormaDePagamentoTEF = txtNomeForma
                               BlockInput False
                               If Not PrepararVendaTEF(cNumeroVenda, nValorVendaTEF, cNomeFormaDePagamentoTEF, CStr(cMensagemFechamento)) Then Exit Function
                               BlockInput True
                               bVendaTEF = True
                               
                            Else
                            
                                While vControleCupomFiscal = False
                                                                                                                   
                                        If IsNull(data5.Recordset!Impresso_ECF) Then
                                            cLetra = IIf(IsNull(data5.Recordset.Fields("letra").Value), "A", data5.Recordset.Fields("letra").Value)
                                            
                                            Set rstAdoConsulta = CheckOut.dDao.GerarResultSet("SELECT * FROM CondicoesdeVenda WHERE (loja =" & RetornaCodigoLojaMatriz & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "'")
                                            
                                            
                                            If rstAdoConsulta.RecordCount > 0 Then
                                                txtNomeForma = rstAdoConsulta!descricao
                                            Else
                                                txtNomeForma = data5.Recordset!GRUPOFORMA
                                            End If
                                            If bImprimirCNVF Then
                                                cFormaCNFV = txtNomeForma
                                                nValorCNFV = data5.Recordset!valor
                                            End If
                                            
                                            
                                            nRet = ECF_EfetuaFormaPagamento(txtNomeForma, FormatarNumero2(data5.Recordset!valor))
                                            
                                                                                      
                                            If nRet <> 1 Then
                                                BlockInput (False)
                                                'MsgBox "Forma " & data5.Recordset!GRUPOFORMA & " - Valor " & FormatarNumero2(data5.Recordset!valor)
                                                If MsgBox("Não foi possivel finalizar o CUPOM FISCAL (" & vRetorno & "). Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                                                   BlockInput (True)
                                                   vControleCupomFiscal = True
                                                   FinalizaCupomFiscalSweda = 0
                                                   Exit Function
                                                End If
                                                BlockInput (True)
                                            Else
                                                vControleCupomFiscal = True
                                                data5.Recordset!Impresso_ECF = "S"
                                                data5.Recordset.Update
                                            End If
                                        End If
                                Wend
                            End If
                            data5.Recordset.MoveNext
                    Wend
               End With
               BlockInput (False)
               'If Not VerSeAImpressoraSweedaEstaLigada() Then
               '   MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
               '   FinalizaCupomFiscalSweda = 0
               '   BlockInput (True)
               '   Exit Function
               'Else
                    If Not bVendaTEF Then
                        nRet = ECF_TerminaFechamentoCupom(cMensagemFechamento)
                        If nRet <> 1 Then
                            BlockInput (False)
                            FinalizaCupomFiscalSweda = 0
                            BlockInput (True)
                            Exit Function
                        End If
                    End If
               'End If
               
         End If
         
         
         If bImprimirCNVF Then
            Sweda_ImprimirCNFV CStr(cNumeroCupomFiscalECF), nCodigoVenda, cFormaCNFV, nValorCNFV, cDadosCartao
         End If
        FinalizaCupomFiscalSweda = 1

End If
   
FinalizaCupomFiscalSweda = 1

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
       If data5.Recordset.RecordCount = 1 And data5.Recordset!Forma = "1.1" Then
          With data5.Recordset
               .MoveFirst
               nTotal = 0
               While Not .EOF
                         nTotal = nTotal + !valor
                         .MoveNext
               Wend
               If nTotal < CCur(TOTALVENDA) Then
                   grdDataGrid.Visible = True
                   codpg.Visible = True
                   codpg.SetFocus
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
                   codpg.Visible = True
                   codpg.SetFocus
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
               adoCaixas.RecordSource = "SELECT* FROM caixas WHERE codigo = " & cCodCaixa & "AND Loja=" & Form1.lojaAtual.Recordset!Codigo
               adoCaixas.Refresh
               With adoCaixas.Recordset
                   If .RecordCount > 0 Then
                       Open Replace(GetImpressoraOrcamento2, ":", "") For Output As #1
                       If !ImpressoraNaoFiscal = "Daruma" Then
                           Print #1, Chr(27) & "p" ' Muda o passo p/ 8 LPP
                       ElseIf !ImpressoraNaoFiscal = "Bematech" Then
                           Print #1, Chr(27) & Chr(118) & Chr(140)
                       ElseIf !ImpressoraNaoFiscal = "Sweda" Then
                            Print #1, Chr(27) & "&01248"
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
                   If !Forma = "1.1" Then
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
            AcionaGavetaDinheiro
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
                            cDestino = !destino
                            data7.Recordset.MoveFirst
                             If .EOF Then
                                .AddNew
                                !idunico = GerarNovoCodigoTabela(data7.ConnectionString, "parcorc")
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
                             !destino = cDestino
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
        nChaveunica = !idunico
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

    If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
        If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
           nValorResgate = CheckOut.cRetornoCartaoFidelidade("ValorResgate")
        End If
    End If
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
   codpg.Visible = True
   With data5.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          codpg = !GRUPOFORMA
       End If
   End With
   
   grdDataGrid.Visible = True
   SendKeys "{tab}"
   'PERC_ACRESCIMO.SetFocus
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
   Dim nValorDesconto As Currency
   If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
      If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
         nValorDesconto = CheckOut.cRetornoCartaoFidelidade("ValorResgate")
      End If
   End If
   Dim nPerDescPermitido As Currency
   Dim nDescPermitido As Currency
   
   nPerDescPermitido = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("descontomaximo").Value), 0, Form1.lojaAtual.Recordset.Fields("descontomaximo").Value)
   
   nDescPermitido = Round(CCur(VALORVENDA) * Round(nPerDescPermitido / 100, 2), 2)
   
   If CCur(DESCONTO) - nValorDesconto > nDescPermitido Then
      If CCur(DESCONTO) >= CCur(VALORVENDA) Then
         MsgBox "Desconto não permitido", vbExclamation, "DinnamuS"
         DESCONTO = 0
         PERCDESCONTO = 0
         TOTALVENDA = VALORVENDA
         DESCONTO.SetFocus
         Exit Sub
      End If
      LiberarComSenha.vLiberaLiberarDesconto = "S"
      LiberarComSenha.Show 1
      If LiberadoDesconto = "" Then
         MsgBox "Você não possui PERMISSÃO para efetuar esta operação ", vbExclamation, "DinnamuS"
         TOTALVENDA = CCur(VALORVENDA)
         ntotalavista = TOTALVENDA
         DESCONTO = 0
         PERCDESCONTO = 0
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
    Dim nValorResgate As Currency
    If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
        If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
           nValorResgate = CheckOut.cRetornoCartaoFidelidade("ValorResgate")
        End If
    End If
    Dim nPercDescontoPadrao As Currency
    
    If Not IsNull(Form1.lojaAtual.Recordset.Fields("descontomaximo").Value) Then
       nPercDescontoPadrao = Form1.lojaAtual.Recordset.Fields("descontomaximo").Value
       If nPercDescontoPadrao > 0 Then
          PERCDESCONTO = nPercDescontoPadrao
          DESCONTO = Round(CCur(VALORVENDA) * Round(nPercDescontoPadrao / 100, 2), 2)
       Else
          PERCDESCONTO = "0"
          DESCONTO = "0"
          PERC_ACRESCIMO = "0"
          VAL_ACRESCIMO = "0"
       End If
    End If
     
    If nValorResgate > 0 Then
        DESCONTO = CCur(DESCONTO) + nValorResgate
        'PERCDESCONTO = (CCur(DESCONTO) / CCur(VALORVENDA)) * 100
        DESCONTO.SetFocus
    Else
        PERCDESCONTO.SetFocus
    End If
        
    
    TOTALVENDA = Truncamento(CheckOut.Total)
    
    
    

    data11.RecordSource = "SELECT * FROM TIPOSDEPAGAMENTOS WHERE LOJA=" & RetornaCodigoLojaMatriz & " AND (tipodoc='Cupom Fiscal' OR tipodoc='Orçamento') AND ((Bloqueado <> 1) OR (Bloqueado IS NULL)) order by descricao"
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
        codpg = data11.Recordset!descricao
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
    codpg.Visible = True
    grdDataGrid.Visible = True
    MaskEdBox2 = ""

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub grdDataGrid_GotFocus()
On Error GoTo ssj

If data5.Recordset.AbsolutePosition > 0 Then
    data5.Recordset.MoveFirst
    While Not data5.Recordset.EOF
          ntotalavista = Truncamento(ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor))
          nValorAtrib = Truncamento(nValorAtrib + data5.Recordset!valor)
          data5.Recordset.MoveNext
    Wend
End If
     
nTotalVendaLiq = CCur(Truncamento(CheckOut.Total)) + CCur(VAL_ACRESCIMO) - CCur(nValorAtrib)
If nTotalVendaLiq = 0 Then
    'MsgBox "O valor ja foi informado nas formas de pagamento", vbInformation
    'DBGrid3_KeyPress 13
    codpg.Visible = False
    grdDataGrid.Visible = False
    dbgrid3.SetFocus
    SendKeys "{end}"
    Exit Sub
    
End If

     
Exit Sub
ssj:
MsgBox Err.Description

End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
On Error GoTo ssj
Dim nPercAcrescimo As Currency
Dim nValAcrescimo As Currency
Dim nTotalVendaBruta As Currency
Dim nTotalVendaLiq As Currency
If KeyAscii = vbKeyBack Then
   codpg.SetFocus
End If
If KeyAscii = 13 Then
     data5.Refresh
     ntotalavista = 0
     nValorAtrib = 0
     If data11.Recordset.AbsolutePosition > 0 Then
        nPercAcrescimo = IIf(IsNull(data11.Recordset!Acrescimo), 0, data11.Recordset!Acrescimo)
     End If
     
     
     nTotalVendaBruta = CCur(Truncamento(CheckOut.Total))
     
     
     If data5.Recordset.RecordCount > 0 Then
         data5.Recordset.MoveFirst
         While Not data5.Recordset.EOF
               ntotalavista = Truncamento(ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor))
               nValorAtrib = Truncamento(nValorAtrib + data5.Recordset!valor)
               data5.Recordset.MoveNext
         Wend
     End If
     
     nTotalVendaLiq = nTotalVendaBruta + CCur(VAL_ACRESCIMO) - CCur(nValorAtrib)
     
     
     nTotalVendaLiq = CCur(Truncamento(CheckOut.Total)) + CCur(VAL_ACRESCIMO) - CCur(nValorAtrib)
     If nTotalVendaLiq = 0 Then
        
        SendKeys "{end}"
        Exit Sub
        
     End If
     If nPercAcrescimo > 0 Then
        nValAcrescimo = Round(nTotalVendaLiq * (nPercAcrescimo / 100), 2)
        PERC_ACRESCIMO = nPercAcrescimo
        VAL_ACRESCIMO = nValAcrescimo
     End If
     nTotalVendaLiq = nTotalVendaLiq + nValAcrescimo
     
     TOTALVENDA = CCur(Truncamento(CheckOut.Total)) - CCur(DESCONTO) + CCur(VAL_ACRESCIMO)
     
        
     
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
    Dim clDAdosVencimentoCliente As New Collection
    If IsNumeric(CheckOut.txCodCliente) And Trim(CheckOut.txCodCliente) <> "0" And data11.Recordset.Fields("Destino").Value = "A Receber & Crediario" Then
       Set clDAdosVencimentoCliente = PegarDadosVencimentoCliente(CheckOut.dDao, CheckOut.txCodCliente)
       If clDAdosVencimentoCliente.Count > 0 Then
          If clDAdosVencimentoCliente(2) = "No Mês" Then
             dPrimeiroVencimento = CDate(clDAdosVencimentoCliente(1) & "/" & Month(Date) & "/" & Year(Date))
          Else
            dPrimeiroVencimento = CDate(clDAdosVencimentoCliente(1) & "/" & Month(DateAdd("M", 1, Date)) & "/" & Year(Date))
          End If
       End If
    End If
       
       
    nParcelasAReceber = 0
       
        If data11.Recordset!utilizacheque = "N" Then  ' UtilizaCheque - Controla o detalhamento de parcelas
           If clDAdosVencimentoCliente.Count = 0 Then
              DetalheForma.nDiasIntervalo = IIf(IsNull(data11.Recordset!intervalo), 30, data11.Recordset!intervalo)
              DetalheForma.bVencimentoCliente = False
           Else
              DetalheForma.primeirovencimento = dPrimeiroVencimento
              DetalheForma.bVencimentoCliente = True
           End If
           DetalheForma.vFormulario = "CheckOut"
           DetalheForma.vTipoPagamento = data11.Recordset!destino
           DetalheForma.Show 1
           If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
              Exit Sub
           End If
        End If
       
        .AddNew
        !idunico = GerarNovoCodigoTabela(data5.ConnectionString, "pagtoorc")
        
        !Codigo = CheckOut.NumeroVenda
        !CodForma = data11.Recordset!Codigo
        !Forma = data11.Recordset!GRUPOFORMA
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        !GRUPOFORMA = data11.Recordset!descricao
        !idforma = data11.Recordset!ChaveUnica
        !valor = nTotalVendaLiq 'Replace(TOTALVENDA, ",", ".")
        !TEF = IIf(IsNull(data11.Recordset!TEF), "N", data11.Recordset!TEF)
        !usarcnfv = IIf(IsNull(data11.Recordset!usarcnfv), False, data11.Recordset!usarcnfv)
        !datafat = Date
        !destino = data11.Recordset!destino
        !Cartao = data11.Recordset!Cartao
        !avista = data11.Recordset!avista
        !letra = data11.Recordset!letra
        !dias = nValAcrescimo
        data5.Recordset.Update
        '!valor = Truncamento(!valor - nValorAtrib)
        data5.Recordset.MoveLast
        nIdUnicoPgto = !idunico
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
              'data5.Recordset!dias = 0
              data5.Recordset!datafat = Date
              cControle = Mid(Time, 7, 2)
              data5.Recordset!controle = cControle
              'data5.Recordset!valor = Replace(TOTALVENDA, ",", ".")
              data5.Recordset.Update
              'data5.Recordset!valor = Truncamento(data5.Recordset!valor - nValorAtrib)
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
                   ChequesOrc.datPrimaryrs.RecordSource = "select * from chequesorcamento where orc='" & CheckOut.dadosorc.Recordset!Codigo & "-" & cControle & "'"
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
                          
                           data4.RecordSource = "select * from clientes where  codigo=" & CheckOut.txCodCliente & " and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, data4.ConnectionString) & ")"
                           data4.Refresh
                           If data4.Recordset.RecordCount = 0 Then
                              MsgBox "Para a forma de pagto cheque é preciso informa o cliente", vbExclamation
                              ExcluirFormaPagamento True
                              Exit Sub
                           End If
                           data4.Recordset.MoveFirst
                           If Not IsNull(data4.Recordset!CPF) Then
                              cCPF = data4.Recordset!CPF
                           Else
                              cCPF = ""
                              
                           End If
                           Incluir_cheque CheckOut.NumeroVenda, nParc, Emissao, dDataVencimento, nValorParcela, CheckOut.dcCliente, CheckOut.dcCliente, cCPF, cCPF, CheckOut.txCodCliente, cControle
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
                                           cCPF = data4.Recordset!CPF
                                       Else
                                          cCPF = ""
                                       End If
                                        
                                       Incluir_cheque CheckOut.NumeroVenda, nParc, Emissao, DateAdd("d", Val(nDias), Date), nValorParcelado * Val(nPerc) / 100, dbcombo1, dbcombo1, cCPF, cCPF, CheckOut.txCodCliente, cControle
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
                 ChequesOrc.vFormulario = "Check-Out"
                 ChequesOrc.Show 1
                 
                 naofaz = "S"
              End If

grdDataGrid.Visible = False
codpg.Visible = False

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
dbgrid1.SetFocus
codpg.Visible = False
 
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
                        If !Forma = "1.1" Then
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
   DoEvents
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
            ElseIf vECF = "SWEDA MFD STxxxx" Then
                    'If VerSeAImpressoraSweedaEstaLigada Then
                    If CheckOut.bAcionarGavata Then
                       ECF_AcionaGaveta
                    End If
                    'End If
            ElseIf vECF = "Corisco" Then
            
            End If
        Else
            DoEvents
            
            adoCaixas.RecordSource = "SELECT* FROM caixas WHERE codigo = " & cCodCaixa & "AND Loja=" & Form1.lojaAtual.Recordset!Codigo
            adoCaixas.Refresh
            
            With adoCaixas.Recordset
                If .RecordCount > 0 Then
                    Open GetImpressoraOrcamento2 For Output As #1
                    If !ImpressoraNaoFiscal = "Daruma" Then
                        Print #1, Chr(27) & "p" ' Muda o passo p/ 8 LPP
                    ElseIf !ImpressoraNaoFiscal = "Bematech" Then
                        Print #1, Chr(27) & Chr(118) & Chr(140)
                    ElseIf !ImpressoraNaoFiscal = "Sweda" Then
                        Print #1, Chr(27) & "&01248"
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

Private Sub PERC_ACRESCIMO_GotFocus()
On Error GoTo dkfdkj

    PERC_ACRESCIMO.SelStart = 0
    PERC_ACRESCIMO.SelLength = Len(PERC_ACRESCIMO)
    
    Dim nValorAcrescimo As Currency
    Dim nPercAcrescimo As Currency
    nValorAcrescimo = CCur(VAL_ACRESCIMO)
    nPercAcrescimo = CCur(PERC_ACRESCIMO)
    
    
    If VerificaAcesso("CHKAcres", , True, "Liberar Alteração do Acrescimo") <> 1 Then
       VAL_ACRESCIMO = nValorAcrescimo
       PERC_ACRESCIMO = nPercAcrescimo
       TOTALVENDA = CCur(Truncamento(CheckOut.Total)) - CCur(DESCONTO)
       If Not codpg.Visible Then
          codpg.Visible = True
          grdDataGrid.Visible = True
       End If
       codpg.SetFocus
    End If
    
    
Exit Sub
dkfdkj:
MsgBox Err.Description
End Sub

Private Sub PERC_ACRESCIMO_KeyPress(KeyAscii As Integer)
On Error GoTo DKFJDKJ
If KeyAscii = 13 Then

    If Len(Trim(PERC_ACRESCIMO)) = 0 Then
        PERC_ACRESCIMO = "0"
    Else
        If CCur(PERC_ACRESCIMO) = 0 Then
           If Not codpg.Visible Then
              codpg.Visible = True
              grdDataGrid.Visible = True
           End If
           codpg.SetFocus
           KeyAscii = 0
           Exit Sub
        End If
    End If
    If PERC_ACRESCIMO = "0" Then
       SendKeys "{tab}"
       If Not codpg.Visible Then
          codpg.Visible = True
          grdDataGrid.Visible = True
       End If
       codpg.SetFocus
    Else
      SendKeys "{tab}"
    End If
    
End If
Exit Sub
DKFJDKJ:
MsgBox Err.Description
End Sub

Private Sub PERC_ACRESCIMO_LostFocus()
On Error GoTo kfjkj
    Dim nPercDescontoPadrao  As Currency
    Dim nValorResgate  As Currency
    If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
        If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
           nValorResgate = CheckOut.cRetornoCartaoFidelidade("ValorResgate")
        End If
    End If
    If nValorResgate <= 0 Then
        If IsNumeric(PERC_ACRESCIMO) Then
            nPercDescontoPadrao = CCur(PERC_ACRESCIMO)
            VAL_ACRESCIMO = Round(CCur(VALORVENDA) * Round(nPercDescontoPadrao / 100, 2), 2)
            VAL_ACRESCIMO.SetFocus
            
        Else
            VAL_ACRESCIMO = 0
        End If
    End If
    
Exit Sub
kfjkj:
MsgBox Err.Description
End Sub

Private Sub PERCDESCONTO_GotFocus()
On Error GoTo dkfdkj

    PERCDESCONTO.SelStart = 0
    PERCDESCONTO.SelLength = Len(PERCDESCONTO)
    
    
    
Exit Sub
dkfdkj:
MsgBox Err.Description
End Sub

Private Sub PERCDESCONTO_KeyPress(KeyAscii As Integer)
On Error GoTo DKFJDKJ
If KeyAscii = 13 Then

    If Len(Trim(PERCDESCONTO)) = 0 Then
        PERCDESCONTO = "0"
    Else
        If CCur(PERCDESCONTO) = 0 Then
            SendKeys "{tab}"
        End If
    End If
    SendKeys "{tab}"
End If
Exit Sub
DKFJDKJ:
MsgBox Err.Description
End Sub

Private Sub PERCDESCONTO_LostFocus()
On Error GoTo kfjkj
    Dim nPercDescontoPadrao  As Currency
    Dim nValorResgate  As Currency
    If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
        If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
           nValorResgate = CheckOut.cRetornoCartaoFidelidade("ValorResgate")
        End If
    End If
    If nValorResgate <= 0 Then
        If IsNumeric(PERCDESCONTO) Then
            nPercDescontoPadrao = CCur(PERCDESCONTO)
            DESCONTO = Round(CCur(VALORVENDA) * Round(nPercDescontoPadrao / 100, 2), 2)
        Else
            DESCONTO = 0
        End If
    End If
    
Exit Sub
kfjkj:
MsgBox Err.Description
End Sub

Private Sub TOTALVENDA_GotFocus()
TOTALVENDA.SelStart = 0
TOTALVENDA.SelLength = Len(TOTALVENDA)
End Sub
Function RetornaNomeVendedor(cCodVenda) As String
On Error GoTo DKFJDKJ
vendedor.RecordSource = "select * from vendedor where codigo=" & cCodVenda & " and loja=" & Form1.lojaAtual.Recordset!Codigo
vendedor.Refresh
CNOME = ""
If vendedor.Recordset.RecordCount > 0 Then
   CNOME = vendedor.Recordset!nome
End If
RetornaNomeVendedor = CNOME
Exit Function
DKFJDKJ:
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
   cTipoNota = "O"
   CheckOut.dadosorc.Recordset!Feito = "S"
   CheckOut.dadosorc.Recordset!recebido = "S"
   CheckOut.dadosorc.Recordset!CodCliente = IIf(Len(Trim(CheckOut.txCodCliente)) = 0, 0, CheckOut.txCodCliente)
   CheckOut.dadosorc.Recordset!Cliente = IIf(Len(Trim(CheckOut.dcCliente)) = 0, 0, CheckOut.dcCliente)
   CheckOut.dadosorc.Recordset!CODVENDEDOR = IIf(IsNumeric(CheckOut.dcVendedor.BoundText), CheckOut.dcVendedor.BoundText, CodUsuarioCaixaVenda)
   CheckOut.dadosorc.Recordset!vendedor = RetornaNomeVendedor(CheckOut.dadosorc.Recordset!CODVENDEDOR)
   CheckOut.dadosorc.Recordset!controlecx = CheckOut.vCodigoControleCX
   CheckOut.dadosorc.Recordset!CODCAIXA = CodOperadorCaixa
   CheckOut.dadosorc.Recordset!ObjetoCaixa = CODCAIXA
   CheckOut.dadosorc.Recordset!valor = TOTALVENDA
   CheckOut.dadosorc.Recordset!totalbruto = VALORVENDA
   CheckOut.dadosorc.Recordset!Filial = CheckOut.nFilial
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
        nIncidencia = IIf(IsNull(!Incidencia), 0, !Incidencia)
        nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
  End With
 
  With CheckOut.dadosorc.Recordset
       data5.Recordset.MoveFirst
       While Not data5.Recordset.EOF
                
                data5.Recordset!controlecx = CheckOut.vCodigoControleCX
                data5.Recordset!CODCAIXA = CodOperadorCaixa
                data5.Recordset!ObjetoCaixa = CODCAIXA
                data5.Recordset.Update
                
                If data5.Recordset!destino = "A Receber & Crediario" Then
                    data6.RecordSource = "select * from caixa where codigo=null"
                    data6.Refresh
                    With data6.Recordset
                        .AddNew
                        !Codigo = GerarNovoCodigoTabela(data6.ConnectionString, "caixa")
                        !descricao = "Doc Nº " & CheckOut.dadosorc.Recordset!Codigo
                        !TIPO = "Entrada"
                        !conta = data5.Recordset!Forma
                        !inicio = "P"
                        !Data = Date
                        !LOJA = Form1.lojaAtual.Recordset!Codigo
                        !valor = Truncamento(data5.Recordset!valor)
                        !CodigoOrc = CheckOut.dadosorc.Recordset!Codigo
                        !CODCAIXA = CodOperadorCaixa
                        !ObjetoCaixa = cCodCaixa
                        !controlecx = CheckOut.vCodigoControleCX
                        .Update
                    End With
                   
                   DATA8.Refresh
                   data7.Recordset.MoveFirst
                   
                   While Not data7.Recordset.EOF
                         If data7.Recordset!controle = data5.Recordset!controle Then
                            cImprimeCarne = data7.Recordset!tipodoc
                            DATA8.Recordset.AddNew
                            DATA8.Recordset!Codigo = GerarNovoCodigoTabela(data7.ConnectionString, "ARECEBER")
                            DATA8.Recordset!TITULO = CheckOut.dadosorc.Recordset!Codigo
                            DATA8.Recordset!digito = data7.Recordset!parcela
                            DATA8.Recordset!CodCliente = IIf(Len(Trim(CheckOut.txCodCliente)) = 0, 0, CheckOut.txCodCliente)
                            DATA8.Recordset!nome = IIf(Len(Trim(CheckOut.dcCliente)) = 0, 0, CheckOut.dcCliente)
                            DATA8.Recordset!CodForma = data5.Recordset!CodForma
                            DATA8.Recordset!Forma = data5.Recordset!Forma
                            DATA8.Recordset!valor = Truncamento(data7.Recordset!valor)
                            DATA8.Recordset!Valorrestante = Truncamento(data7.Recordset!valor)
                            DATA8.Recordset!Emissao = Date
                            DATA8.Recordset!Vencimento = data7.Recordset!Data
                            DATA8.Recordset!DataResto = data7.Recordset!Data
                            DATA8.Recordset!TipoJuros = nTipo
                            DATA8.Recordset!Incidencia = nIncidencia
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
                            baixarec.Recordset!ChaveUnica = GerarNovoCodigoTabela(data7.ConnectionString, "baixarec")
                            
                            baixarec.Recordset.Update

                          End If
                          data7.Recordset.MoveNext
                    Wend
                    If cImprimeCarne = "Carnê" Then
                       'ImprimeCarne
                    End If
                    
                ElseIf data5.Recordset!destino = "Cartao de Credito" Then
                                data6.RecordSource = "select * from caixa where codigo=null"
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !Codigo = GerarNovoCodigoTabela(data6.ConnectionString, "caixa")
                                    !descricao = "Orçamento Nº " & CheckOut.dadosorc.Recordset!Codigo
                                    !TIPO = "Entrada"
                                    !conta = data5.Recordset!Forma
                                    !inicio = "P"
                                    !Data = Date
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !valor = Truncamento(data5.Recordset!valor)
                                    !CodigoOrc = CheckOut.dadosorc.Recordset!Codigo
                                    !CODCAIXA = CodOperadorCaixa
                                    !ObjetoCaixa = cCodCaixa
                                    !controlecx = CheckOut.vCodigoControleCX
                                    .Update
                                End With
                       GeraCartao
                ElseIf data5.Recordset!destino = "Cheques Recebidos" Then
                        DoEvents
                        data6.RecordSource = "select * from caixa where codigo=null"
                        data6.Refresh
                        With data6.Recordset
                            .AddNew
                            !Codigo = GerarNovoCodigoTabela(data6.ConnectionString, "caixa")
                            !descricao = "Orçamento Nº " & CheckOut.dadosorc.Recordset!Codigo
                            !TIPO = "Entrada"
                            !conta = data5.Recordset!Forma
                            !Data = Date
                            !inicio = "P"
                            !valor = data5.Recordset!valor
                            !LOJA = Form1.lojaAtual.Recordset!Codigo
                            !CodigoOrc = CheckOut.dadosorc.Recordset!Codigo
                            !CODCAIXA = CodOperadorCaixa
                            !ObjetoCaixa = CODCAIXA
                            !controlecx = CheckOut.vCodigoControleCX
                            .Update
                        End With
                        CHEQUES.RecordSource = "Select * from cheques where numero=null"
                        CHEQUES.Refresh
                        historico.Refresh
                        With CHEQUES.Recordset
                            ChequesOrc.datPrimaryrs.RecordSource = "select * from chequesorcamento where orc='" & CheckOut.dadosorc.Recordset!Codigo & "-" & data5.Recordset!controle & "'"
                            ChequesOrc.datPrimaryrs.Refresh
                            data7.Recordset.MoveFirst
                            While Not data7.Recordset.EOF
                                 If data7.Recordset!controle = data5.Recordset!controle Then
                                    .AddNew
                                    !chaveid = GerarNovoCodigoTabela(data6.ConnectionString, "cheques")
                                    !Numero = CheckOut.dadosorc.Recordset!Codigo
                                    !orc = ChequesOrc.datPrimaryrs.Recordset!orc
                                    !parcela = ChequesOrc.datPrimaryrs.Recordset!parcela
                                    !depositar = data7.Recordset!Data
                                    !Emissao = Date
                                    !CodCliente = IIf(Len(Trim(CheckOut.txCodCliente)) = 0, 0, CheckOut.txCodCliente)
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
                                        !ChaveUnica = GerarNovoCodigoTabela(historico.ConnectionString, "moviSituCH")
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
                                
                ElseIf data5.Recordset!destino = "Caixa" Then
                       DoEvents
                       data7.Recordset.MoveFirst
                       While Not data7.Recordset.EOF
                             If data7.Recordset!Data = Date And data7.Recordset!controle = data5.Recordset!controle Then
                                nValor = data7.Recordset!valor
                                data6.RecordSource = "select * from caixa where codigo=null"
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !Codigo = GerarNovoCodigoTabela(data6.ConnectionString, "caixa")
                                    !descricao = "Orçamento Nº " & CheckOut.dadosorc.Recordset!Codigo
                                    !TIPO = "Entrada"
                                    !inicio = "P"
                                    !conta = data5.Recordset!Forma
                                    !LOJA = Form1.lojaAtual.Recordset!Codigo
                                    !Data = data7.Recordset!Data
                                    !valor = nValor
                                    !CodigoOrc = CheckOut.dadosorc.Recordset!Codigo
                                    !CODCAIXA = CodOperadorCaixa
                                    !ObjetoCaixa = cCodCaixa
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

If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
   CheckOut.dDao.IniciarTransaction
   If ProcessarCartaoFidelidade Then
      CheckOut.dDao.GravarTransacao
   Else
      CheckOut.dDao.DefazerTransacao
   End If
End If
FechaVenda = True

Exit Function
UpdateErr:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)
Resume Next
End Function
Function ProcessarCartaoFidelidade() As Boolean
On Error GoTo skfjdkj

Dim nValorAcumuladoVenda As Currency
    
nValorAcumuladoVenda = CheckOut.cCartaoDinnamuS.CalcularPontuacao(CheckOut.dadosorc.Recordset!Codigo)

If Not CheckOut.cCartaoDinnamuS.AcumularVenda(CheckOut.dDao, nValorAcumuladoVenda, CheckOut.cRetornoCartaoFidelidade("Idunico")) Then Exit Function

If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
   If Not CheckOut.cCartaoDinnamuS.RealizarResgate(CheckOut.dDao, CheckOut.cRetornoCartaoFidelidade("Idunico"), CheckOut.cRetornoCartaoFidelidade("ValorResgate"), CheckOut.cRetornoCartaoFidelidade("Caixa"), CheckOut.cRetornoCartaoFidelidade("Autorizado")) Then Exit Function
End If

ProcessarCartaoFidelidade = True

Exit Function
skfjdkj:
MsgBox Err.Description
Resume Next
End Function
Function AutorizaVenda(nCodigoCliente As Long, cNomeCliente As String, nValorLimite As Currency, nNumeroVenda As Long) As Boolean
On Error GoTo errroAutoriza

Dim bControlaLimite As Boolean: Dim bControlaAtraso As Boolean
bControlaLimite = IIf(IsNull(Form1.lojaAtual.Recordset!ControleLimiteCredito), False, Form1.lojaAtual.Recordset!ControleLimiteCredito)
bControlaAtraso = IIf(IsNull(Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso), False, Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso)
Dim nValorVendaDuplicata As Currency
    
With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 If !destino = "A Receber & Crediario" Then
                     nValorVendaDuplicata = IIf(IsNull(!valor), 0, !valor)
                 End If
                  .MoveNext
        Wend
     End If
End With

If bControlaLimite Or bControlaAtraso Then
   
        
    If Not bPodeLiberarVendaAcimaDoLimite Or nCodigoClienteVendaLiberada <> nCodigoCliente Then
       
        If Not bPodeLiberarVendaCredAtraso Then
            If nValorVendaDuplicata > 0 And bControlaAtraso And ValorEmAbertoDuplicata(nCodigoCliente, Form1.lojaAtual.Recordset!Codigo, True) > 0 Then
               Dim nCodigoUsuario As Integer
               MsgBox UCase("Existe(m) pelo menos uma duplicata em Atraso. " & vbCrLf & vbCrLf & "Esta venda somente poderá ser Autorizada mediante senha"), vbInformation, "Duplicatas em Atraso"
               naofaz = "S"
                
               nCodigoUsuario = FormularioIdentificarUsuario()
               
               If nCodigoUsuario = 0 Then Exit Function
               
               bPodeLiberarVendaCredAtraso = False
               If VerificaAcesso("VendaCredAtraso", nCodigoUsuario, True) > 0 Then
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
              'ConsultaDuplicatas.txtfields(2).Text = txtfields(2)
              ' ConsultaDuplicatas.nome = dbcombo1
              'ConsultaDuplicatas.bPodeTentarLiberar = True
              'ConsultaDuplicatas.nLimiteTotal = nValorLimite
              'ConsultaDuplicatas.Show 1
              If nCodigoClienteVendaLiberada = 0 Then Exit Function
              If Not bPodeLiberarVendaAcimaDoLimite Then
                   bPodeLiberarVendaAcimaDoLimite = False
                   MsgBox "Você não possui autorização para liberar esta operação", vbInformation, Me.Caption
                   Exit Function
              Else
                   bPodeLiberarVendaAcimaDoLimite = True
        
              End If
           End If
        End If
    End If
End If
If nValorVendaDuplicata > 0 And CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
   
   frmSenhaCartao.lblDependente = IIf(Len(Trim(CheckOut.cRetornoCartaoFidelidade("Dependente"))) > 0, CheckOut.cRetornoCartaoFidelidade("Dependente"), "( " & CheckOut.cRetornoCartaoFidelidade("CartaoFidelidade") & " ) - " & CheckOut.cRetornoCartaoFidelidade("Nome"))
   frmSenhaCartao.cSenhaCartao = CheckOut.cRetornoCartaoFidelidade("senha")
   frmSenhaCartao.Show 1
   If Not CheckOut.bIdentificouSenhaCartao Then
      MsgBox "Venda não autorizada", vbInformation, "Cartao Fidelidade"
      Exit Function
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
             !Codigo = GerarNovoCodigoTabela(dadosmov.ConnectionString, "dadosmoviestoque")
             !codmov = "2"
             !nomemov = "Saida por Venda"
             !tipomov = "S"
             !Data = Date
             !valor = totalmov
             !Feito = "S"
             !LOJA = Form1.lojaAtual.Recordset!Codigo
             !codigovenda = Val(CheckOut.NumeroVenda)
             .Update
             nCodigoMovEstoque = !Codigo
        End With
        
        With CheckOut.itensorc.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               AbrirConexaoUniversal True
               While Not .EOF
                         If nPercDesconto = 0 Then
                            !liquido = !Total
                         Else
                            nLiquido = !Total - (!Total * nPercDesconto) / 100
                            !liquido = nLiquido
                         End If
                         !custo = !custo * !Quantidade
                         .Update
                         
                         nQuantMov = !Quantidade
                         nCodprodMov = !CodProd
                         nCodProd = !CodProd
                         cDescricao = !descricao
                         nQuant = !Quantidade
                         nPreco = !Preco
                         nTotal = !Total
                         cCodCor = !codcor
                         CCodTam = !codtam
                         cNomeCor = !nomecor
                         cUnidade = !Unidade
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
                                 
                                 Atendimento_BaixaEstoque_Filial CDbl(nCodProd), CCur(nQuant), "S", CheckOut.nFilial, Form1.lojaAtual.Recordset!Codigo
                                  
                                 .Update
                                 With itensmoviestoque.Recordset
                                      .AddNew
                                      !ChaveUnica = GerarNovoCodigoTabela(itensmoviestoque.ConnectionString, "itensmovestoque")
                                      !Codigo = nCodigoMovEstoque
                                      !CodProd = nCodProd
                                      !descricao = cDescricao
                                      !codmov = "2"
                                      !nomemov = "Saida por Venda"
                                      !tipomov = "S"
                                      !Data = Date
                                      !Quantidade = nQuant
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
               FechaConexaoUniversal , True
            End If
            
        End With
        AtualizaEstoque = 1
   
   Exit Function
   
eorirk:
BlockInput (False)
MsgBox Err.Description
BlockInput (True)


End Function

Sub GeraCartao()
On Error GoTo dkdfkj

Cartoes.Refresh
With Cartoes.Recordset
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
                                  If !destino = "Cartao de Credito" And !controle = data5.Recordset!controle Then
                                     nTotalParcelas = nTotalParcelas + 1
                                  End If
                                  .MoveNext
                            Wend
                         End If
                    End With
                    
                    With dadoscartao.Recordset
                         .AddNew
                         !idunico = GerarNovoCodigoTabela(dadoscartao.ConnectionString, "vendascartao")
                         !codigovenda = nCodigoVenda
                         !doc = CheckOut.NumeroVenda
                         !Emissao = Date
                         !nomecartao = Cartoes.Recordset!nome
                         !codigocartao = data5.Recordset!Cartao
                         !NumerodeParcelas = nTotalParcelas
                         !valornominal = Truncamento(data5.Recordset!valor)
                         !avista = IIf(data5.Recordset!avista = "S", True, False)
                         !intervalo = interv
                         !percentual = nPerc
                         !NomeCliente = dbcombo1
                         !LOJA = Form1.lojaAtual.Recordset!Codigo
                         .Update
                         nCodId = !idunico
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
                    nDiasInt = Cartoes.Recordset!intervalo
                    
                    data7.Recordset.MoveFirst
                    dtParcelas.Refresh
                    
                    While Not data7.Recordset.EOF
                          If data7.Recordset!controle = data5.Recordset!controle Then
                          With dtParcelas.Recordset
                                .AddNew
                                !codigovenda = nCodigoVenda
                                !CodigoId = GerarNovoCodigoTabela(dtParcelas.ConnectionString, "ParcVendaCartao")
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
                                
                                
                                !Vencimento = dDiaVencimento
                                !valor = nParcelaNominal
                                !credito = Truncamento(nParcelaNominal - nParcelaNominal * Val(nPerc) / 100)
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

Private Sub VAL_ACRESCIMO_GotFocus()
    
On Error GoTo skdjskj

    If CheckOut.cRetornoCartaoFidelidade.Count > 0 Then
        If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
           nValorResgate = CheckOut.cRetornoCartaoFidelidade("ValorResgate")
        End If
    End If
    VAL_ACRESCIMO.SelStart = 0
    VAL_ACRESCIMO.SelLength = Len(VAL_ACRESCIMO)
    
    Dim nValorAcrescimo As Currency
    Dim nPercAcrescimo As Currency
    nValorAcrescimo = CCur(VAL_ACRESCIMO)
    nPercAcrescimo = CCur(PERC_ACRESCIMO)
    
    
    If VerificaAcesso("CHKAcres", , True, "Liberar Alteração do Acrescimo") <> 1 Then
       VAL_ACRESCIMO = nValorAcrescimo
       PERC_ACRESCIMO = nPercAcrescimo
       TOTALVENDA = CCur(Truncamento(CheckOut.Total)) - CCur(DESCONTO) + nValorAcrescimo
       If Not codpg.Visible Then
          codpg.Visible = True
          grdDataGrid.Visible = True
       End If
       codpg.SetFocus
    End If
    
    
    'Total = VALORVENDA
    'MaskEdBox1 = 0
    'MaskEdBox2 = 0
    'LimparFormas

Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
    
    
End Sub

Private Sub VAL_ACRESCIMO_KeyPress(KeyAscii As Integer)
On Error GoTo DKFJDKFJDK

If KeyAscii = 13 Then
   TOTALVENDA = Truncamento(CCur(VALORVENDA) - CCur(IIf(Len(Trim(DESCONTO)) = 0, 0, DESCONTO)) + CCur(IIf(Len(Trim(VAL_ACRESCIMO)) = 0, 0, VAL_ACRESCIMO)))
   ntotalavista = TOTALVENDA
   codpg.Visible = True
   With data5.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          codpg = !GRUPOFORMA
       End If
   End With
   grdDataGrid.Visible = True
   codpg.SetFocus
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

Private Sub VAL_ACRESCIMO_LostFocus()
On Error GoTo DKFJDKFJDK
        
If IsNumeric(VAL_ACRESCIMO) Then
   If CCur(VAL_ACRESCIMO) < 0 Then
      MsgBox "Somente valores positivos são aceitos", vbInformation
      VAL_ACRESCIMO = "0"
      PERC_ACRESCIMO = "0"
   End If
Else
    MsgBox "Informe um valor Válido", vbInformation
    VAL_ACRESCIMO = "0"
    PERC_ACRESCIMO = "0"
End If

Exit Sub
DKFJDKFJDK:
MsgBox Err.Description
Resume Next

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
                 
                           nValorDuplicata = nValorDuplicata + IIf(IsNull(!Valorrestante), 0, !Valorrestante)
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

Private Sub Incluir_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista)
On Error GoTo kdjskjsd

        With data7.Recordset
             .AddNew
             !idunico = GerarNovoCodigoTabela(data7.ConnectionString, "parcorc")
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
Private Sub Incluir_cheque(ByVal cOrc, ByVal nParcela, ByVal dEmisao, ByVal dDepositar, ByVal nValor, ByVal cNomeCliente, ByVal cTitular, ByVal cCPFCliente, ByVal cCPFtitular, ByVal cCodCliente, ByVal cControle)
On Error GoTo skdjskj

          With ChequesOrc.datPrimaryrs.Recordset
               .AddNew
               !chaveid = GerarNovoCodigoTabela(ChequesOrc.datPrimaryrs.ConnectionString, "CHEQUES")
               !orc = cOrc & "-" & cControle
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


Function TextoCartaoFidelidade(cNomeCliente As String, nCodigoNota As Long, clDadosCartao As Collection) As String
On Error GoTo skdjskj
Dim nValorDaVenda As Currency
Dim nValorResgate As Currency

If CheckOut.cRetornoCartaoFidelidade("Tipo") = "Resgate" Then
   nValorResgate = CheckOut.cRetornoCartaoFidelidade("ValorResgate")
End If

nValorDaVenda = CheckOut.cCartaoDinnamuS.CalcularPontuacao(nCodigoNota)
Dim cTexto As String

cTexto = clDadosCartao("CartaoFidelidade") & " - " & cNomeCliente & vbCrLf
cTexto = cTexto & "PONTUACAO ATUAL       :" & Padl(RTrim(LTrim(Format(clDadosCartao("SaldoAtual") - nValorResgate, "###,##0.00"))), 9) & vbCrLf
cTexto = cTexto & "ACUMULADO NESTA VENDA :" & Padl(Format(nValorDaVenda, "###,##0.00"), 9) & vbCrLf
cTexto = cTexto & "VALOR PONTUACAO FINAL :" & Padl(Format(nValorDaVenda + clDadosCartao("SaldoAtual") - nValorResgate, "###,##0.00"), 9) & vbCrLf

If Len(Trim(clDadosCartao("Dependente"))) > 0 Then
   cTexto = cTexto & "DEPENDENTE            :" & clDadosCartao("Dependente") & vbCrLf
End If

TextoCartaoFidelidade = cTexto
Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Sweda_ImprimirCNFV(cNumeroCupom As String, nCodigoVenda As Long, cNomeForma As String, nValor As Currency, Optional cDadosCartaoFidelidade As String) As Boolean
On Error GoTo skdjskj

Dim dDaoComprovante As New DAO_DinnamuS.conexao
Dim rstTmp As New ADODB.Recordset
Dim rstTmpDadosorc As New ADODB.Recordset
Dim rstTmpParcelas As New ADODB.Recordset

dDaoComprovante.AbrirConexaoUniversal True

Set rstTmp = dDaoComprovante.GerarResultSet("select * from pagtoorc where codigo=" & nCodigoVenda & " and usarcnfv=1 order by idunico")
Set rstTmpDadosorc = dDaoComprovante.GerarResultSet("select c.codigo,c.nome,c.cpf,c.rg from clientes c inner join dadosorc d on d.codcliente=c.codigo where d.codigo=" & nCodigoVenda)
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        
           While Not .EOF
                            
            nRet = ECF_AbreComprovanteNaoFiscalVinculado(cNomeForma, FormatarNumero2(nValor), "")
            

            
            ECF_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "         ## " & .Fields("GrupoForma").Value & " ##" & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "CLIENTE  : " & rstTmpDadosorc.Fields("NOME").Value & vbCrLf
            If Len(Trim(cDadosCartaoFidelidade)) > 0 Then
               ECF_UsaComprovanteNaoFiscalVinculado cDadosCartaoFidelidade & vbCrLf
            End If
            ECF_UsaComprovanteNaoFiscalVinculado "CODIGO   : " & rstTmpDadosorc.Fields("Codigo").Value & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "CNPJ/CPF : " & rstTmpDadosorc.Fields("CPF").Value & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "IE/RG    : " & rstTmpDadosorc.Fields("RG").Value & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "DOCUMENTO: " & nCodigoVenda & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "==============================================" & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "VENCTO.                                  VALOR" & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "==============================================" & vbCrLf
            Set rstTmpParcelas = dDaoComprovante.GerarResultSet("select * from parcorc where codigo=" & nCodigoVenda & " and controle='" & .Fields("controle").Value & "'")
            
            With rstTmpParcelas
                 If .RecordCount > 0 Then
                     .MoveFirst
                     While Not .EOF
                               ECF_UsaComprovanteNaoFiscalVinculado Format(.Fields("DATA").Value, "dd/mm/yyyy") & "                        " & Padr(Format(.Fields("VALOR").Value, "###,##0.00"), 9, " ") & vbCrLf
                               .MoveNext
                     Wend
                 End If
            End With
            
            ECF_UsaComprovanteNaoFiscalVinculado "==============================================" & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado " RECONHEÇO QUE PAGAREI A IMPORTANCIA " & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado "------------------------------------" & vbCrLf
            ECF_UsaComprovanteNaoFiscalVinculado rstTmpDadosorc.Fields("NOME").Value & vbCrLf
            ECF_FechaComprovanteNaoFiscalVinculado
            
            .MoveNext
            
        Wend
     End If
End With

'If bAbrirCnx Then
'   dDaoDinnamus.FechaConexaoUniversal , True
'End If
dDaoComprovante.FechaConexaoUniversal False, True

Sweda_ImprimirCNFV = True

Exit Function
skdjskj:
MsgBox Err.Description
 
End Function


Function Bematech_ImprimirCNFV(cNumeroCupom As String, nCodigoVenda As Long, cNomeForma As String, nValor As Currency, Optional cDadosCartaoFidelidade As String) As Boolean
On Error GoTo skdjskj

Dim dDaoComprovante As New DAO_DinnamuS.conexao
Dim rstTmp As New ADODB.Recordset
Dim rstTmpDadosorc As New ADODB.Recordset
Dim rstTmpParcelas As New ADODB.Recordset

dDaoComprovante.AbrirConexaoUniversal True
Dim cTexto As String
Set rstTmp = dDaoComprovante.GerarResultSet("select * from pagtoorc where codigo=" & nCodigoVenda & " and usarcnfv=1 order by idunico")
Set rstTmpDadosorc = dDaoComprovante.GerarResultSet("select c.codigo,c.nome,c.cpf,c.rg from clientes c inner join dadosorc d on d.codcliente=c.codigo where d.codigo=" & nCodigoVenda)
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        
           While Not .EOF
           
                            
           
            cTexto = cTexto & " " & vbCrLf
            cTexto = cTexto & "         ## " & .Fields("GrupoForma").Value & " ##" & vbCrLf
            cTexto = cTexto & " " & vbCrLf
            cTexto = cTexto & "CLIENTE  : " & rstTmpDadosorc.Fields("NOME").Value & vbCrLf
            If Len(Trim(cDadosCartaoFidelidade)) > 0 Then
               cTexto = cTexto & cDadosCartaoFidelidade & vbCrLf
            End If
            cTexto = cTexto & "CODIGO   : " & rstTmpDadosorc.Fields("Codigo").Value & vbCrLf
            cTexto = cTexto & " " & vbCrLf
            cTexto = cTexto & "CNPJ/CPF : " & rstTmpDadosorc.Fields("CPF").Value & vbCrLf
            cTexto = cTexto & "IE/RG    : " & rstTmpDadosorc.Fields("RG").Value & vbCrLf
            cTexto = cTexto & "DOCUMENTO: " & nCodigoVenda & vbCrLf
            cTexto = cTexto & "==============================================" & vbCrLf
            cTexto = cTexto & "VENCTO.                                  VALOR" & vbCrLf
            cTexto = cTexto & "==============================================" & vbCrLf
            Set rstTmpParcelas = dDaoComprovante.GerarResultSet("select * from parcorc where codigo=" & nCodigoVenda & " and controle='" & .Fields("controle").Value & "'")
            
            With rstTmpParcelas
                 If .RecordCount > 0 Then
                     .MoveFirst
                     While Not .EOF
                               cTexto = cTexto & Format(.Fields("DATA").Value, "dd/mm/yyyy") & "                        " & Padr(Format(.Fields("VALOR").Value, "###,##0.00"), 9, " ") & vbCrLf
                               .MoveNext
                     Wend
                 End If
            End With
            
            cTexto = cTexto & "==============================================" & vbCrLf
            cTexto = cTexto & " " & vbCrLf
            cTexto = cTexto & " RECONHEÇO QUE PAGAREI A IMPORTANCIA " & vbCrLf
            cTexto = cTexto & " " & vbCrLf
            cTexto = cTexto & " " & vbCrLf
            cTexto = cTexto & "------------------------------------" & vbCrLf
            cTexto = cTexto & rstTmpDadosorc.Fields("NOME").Value & vbCrLf
            Bematech_FI_RelatorioGerencial cTexto
            Bematech_FI_FechaRelatorioGerencial
            
            .MoveNext
            
        Wend
     End If
End With

'If bAbrirCnx Then
'   dDaoDinnamus.FechaConexaoUniversal , True
'End If
dDaoComprovante.FechaConexaoUniversal False, True

Bematech_ImprimirCNFV = True

Exit Function
skdjskj:
MsgBox Err.Description
 
End Function


