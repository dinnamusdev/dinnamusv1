VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form ReajustePreco 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Reajuste da Tabela de Preço"
   ClientHeight    =   5820
   ClientLeft      =   1095
   ClientTop       =   435
   ClientWidth     =   8655
   Icon            =   "ReajustePreco.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5820
   ScaleWidth      =   8655
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Reajustar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   7298
      Picture         =   "ReajustePreco.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   960
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   7298
      Picture         =   "ReajustePreco.frx":2920
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   3240
      Width           =   1095
   End
   Begin VB.TextBox codigo 
      Height          =   300
      Left            =   855
      TabIndex        =   18
      Top             =   480
      Width           =   825
   End
   Begin VB.TextBox descricao 
      Height          =   300
      Left            =   2625
      TabIndex        =   17
      Top             =   480
      Width           =   4275
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDECEE&
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   240
      TabIndex        =   15
      Top             =   4680
      Width           =   6930
      Begin VB.Label status 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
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
         Height          =   585
         Left            =   120
         TabIndex        =   16
         Top             =   270
         Width           =   6435
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Reajuste"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   210
      TabIndex        =   9
      Top             =   3120
      Width           =   6930
      Begin MSMask.MaskEdBox percentual 
         Height          =   285
         Left            =   1065
         TabIndex        =   0
         Top             =   300
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "0.00"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo grupoatual 
         Bindings        =   "ReajustePreco.frx":3522
         Height          =   315
         Left            =   1065
         TabIndex        =   1
         Top             =   630
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "ReajustePreco.frx":3536
         Height          =   315
         Left            =   4215
         TabIndex        =   2
         Top             =   630
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Bindings        =   "ReajustePreco.frx":354D
         Height          =   315
         Left            =   1065
         TabIndex        =   3
         Top             =   1005
         Width           =   5355
         _ExtentX        =   9446
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2010
         TabIndex        =   14
         Top             =   330
         Width           =   150
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   5
         Left            =   180
         TabIndex        =   13
         Top             =   1050
         Width           =   885
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Grupo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   4
         Left            =   3345
         TabIndex        =   12
         Top             =   660
         Width           =   825
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grupo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   3
         Left            =   195
         TabIndex        =   11
         Top             =   690
         Width           =   495
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Percentual"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   2
         Left            =   195
         TabIndex        =   10
         Top             =   315
         Width           =   765
      End
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "ReajustePreco.frx":3566
      Height          =   1365
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   6930
      _ExtentX        =   12224
      _ExtentY        =   2408
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   1244,976
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4995,213
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatPrimaryRs 
      Height          =   330
      Left            =   1560
      Top             =   1800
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
      RecordSource    =   "SELECT * from TABELADEPRECO where codigo=null"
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
      DataField       =   "Descricao"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   2115
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   2760
      Width           =   5010
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Codigo"
      DataSource      =   "datPrimaryrs"
      Height          =   285
      Index           =   0
      Left            =   2130
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   2445
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   330
      Left            =   1560
      Top             =   1800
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
      RecordSource    =   "SELECT * from itensTABELAPRECO WHERE CODIGO=NULL"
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
      Height          =   330
      Left            =   1560
      Top             =   1800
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
      RecordSource    =   "SELECT * from itensgradeproduto WHERE CODIGO=NULL"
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
      Left            =   1560
      Top             =   1800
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
      RecordSource    =   "SELECT * from cadproduto WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc Grupo 
      Height          =   330
      Left            =   1560
      Top             =   1800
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
      Left            =   1560
      Top             =   1800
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
   Begin MSAdodcLib.Adodc fornecedor 
      Height          =   330
      Left            =   1560
      Top             =   1800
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
      RecordSource    =   "SELECT * from fornecedores order by nome"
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
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   1560
      Top             =   1800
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
      RecordSource    =   "SELECT * from itenstabelapreco WHERE CODIGO=NULL"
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
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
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
      Height          =   5580
      Left            =   7200
      TabIndex        =   23
      Top             =   120
      Width           =   1290
   End
   Begin VB.Label Label1 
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
      ForeColor       =   &H00C0FFFF&
      Height          =   270
      Left            =   240
      TabIndex        =   20
      Top             =   495
      Width           =   675
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   270
      Left            =   1725
      TabIndex        =   19
      Top             =   495
      Width           =   780
   End
   Begin VB.Label Label4 
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      Height          =   555
      Left            =   120
      TabIndex        =   21
      Top             =   360
      Width           =   6930
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00C8E4EA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Buscar tabela de Preços"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   22
      Top             =   120
      Width           =   6930
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição:"
      Height          =   195
      Index           =   1
      Left            =   210
      TabIndex        =   6
      Top             =   2775
      Width           =   765
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      Height          =   195
      Index           =   0
      Left            =   225
      TabIndex        =   4
      Top             =   2430
      Width           =   540
   End
End
Attribute VB_Name = "ReajustePreco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim codigogrupo, CodigoFornecedor, codigosubgrupo, ProcessandoReajuste As Integer


Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub Command1_Click()
            
            With data1.Recordset
                If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                      .Delete
                      .MoveNext
                Wend
                End If
            End With
            
End Sub

Private Sub Command2_Click()
            If data1.Recordset.AbsolutePosition + 1 > 0 Then
               data1.Recordset.Delete
               data1.Recordset.MoveNext
            End If
End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
End Sub

 
Private Sub datPrimaryRs_Reposition()
            datPrimaryrs.Caption = "Registro " & datPrimaryrs.Recordset.AbsolutePosition + 1
            data1.RecordSource = "Select * from Itenstabelapreco where codigo='" & txtFields(0) & "'"
            data1.Refresh
            If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
               If datPrimaryrs.Recordset!opcoes = 0 Then
                  Option1 = True
                  Option2 = False
               Else
                  Option1 = False
                  Option2 = True
               End If
            End If
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub DBGrid1_OnAddNew()
 data1.Recordset!codigo = txtFields(0)
End Sub

Private Sub codigo_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 13 Then
   If Len(Trim(codigo)) = 0 Then
      descricao.SetFocus
   Else
      datPrimaryrs.RecordSource = "select * from tabeladepreco where codigo=" & Val(codigo) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      datPrimaryrs.Refresh
   End If
End If


Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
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

Private Sub DataCombo1_LostFocus()
   On Error GoTo dfkjdfjk
        If Len(Trim(DataCombo1)) > 0 And Trim(DataCombo1) <> "TODOS" Then
            With subgrupo.Recordset
                 .MoveFirst
                 .Find ("descricao='" & DataCombo1 & "'")
                 If .EOF Then
                    MsgBox "Sub-Grupo não cadastrado!", vbInformation, "Sub-Grupo"
                    DataCombo1.SetFocus
                    DataCombo1 = ""
                 Else
                    codigosubgrupo = !codigo
                 End If
            End With
        Else
             DataCombo1 = "TODOS"
             codigosubgrupo = 0
        End If
            
            
            Exit Sub
dfkjdfjk:
            MsgBox Err.Description & " DataCombo1_LostFocus"
            Resume Next
End Sub

Private Sub DataCombo2_LostFocus()
   On Error GoTo dfkjdfjk
            If Len(Trim(DataCombo2)) > 0 And Trim(DataCombo2) = "TODOS" Then
            With fornecedor.Recordset
                 .MoveFirst
                 .Find ("nome='" & DataCombo2 & "'")
                 If .EOF Then
                    MsgBox "Fornecedor não cadastrado!", vbInformation, "Sub-Fornecedor"
                    DataCombo2 = ""
                    DataCombo2.SetFocus
                 Else
                    CodigoFornecedor = !idunico
                 End If
            End With
            Else
                DataCombo2 = "TODOS"
                CodigoFornecedor = 0
                cmdUpdate.SetFocus
            End If
            
            
            Exit Sub
dfkjdfjk:
            MsgBox Err.Description & " DataCombo2_LostFocus"
            Resume Next
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub descricao_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdjfk

If KeyCode >= 32 Then
   datPrimaryrs.RecordSource = "Select * from tabeladepreco where descricao like '" & Trim(descricao) & "%' and loja=" & Form1.lojaAtual.Recordset!codigo
   datPrimaryrs.Refresh
  
End If



Exit Sub
dkjfdjfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo dkfdkj
datPrimaryrs.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
datPrimaryrs.Refresh
Grupo.RecordSource = "select * from grupo where loja=" & Form1.lojaAtual.Recordset!codigo
Grupo.Refresh
percentual.SetFocus
percentual = 0
percentual.SelStart = 0
percentual.SelLength = 1
Exit Sub
dkfdkj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)

  
If ProcessandoReajuste = 1 Then
   MsgBox UCase("Existe um procedimento de atualização de preço em andamento. Aguarde a Conclusão"), vbInformation, "Atualização Interrompida"
   Cancel = 1
End If

  Screen.MousePointer = vbDefault
  
End Sub

 

Private Sub cmdAdd_Click()
  On Error GoTo AddErr
   cAtual = datPrimaryrs.RecordSource
   datPrimaryrs.RecordSource = "select max(codigo) as maiorcodigo from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
   datPrimaryrs.Refresh
   nProximoCodigo = IIf(IsNull(datPrimaryrs.Recordset!maiorCodigo), 0, datPrimaryrs.Recordset!maiorCodigo) + 1
   
   datPrimaryrs.RecordSource = "SELECT * FROM TABELADEPRECO WHERE CODIGO=" & nProximoCodigo
   datPrimaryrs.Refresh
   
   With datPrimaryrs.Recordset
                 If .RecordCount = 0 Then
                    cCodigo = 1
                 Else
                    .MoveLast
                    cCodigo = !codigo + 1
                 End If
                 .AddNew
                 !codigo = nProximoCodigo
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 !margemdelucro = 0
              
              .Update
                 txtFields(0).SetFocus
                 
            End With
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
With datPrimaryrs.Recordset
     nRet = MsgBox("Confirma exclusão da TABELA DE PREÇO ?", vbYesNo, "EXCLUSÃO da Tabela de Preço")
     If nRet = 6 Then
       .Delete
     End If
 
End With
datPrimaryrs.Refresh
 
 Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
  On Error GoTo UpdateErr
  
           If Len(Trim(grupoatual)) = 0 Or Len(Trim(DataCombo1)) = 0 Or Len(Trim(DataCombo2)) = 0 Then
               MsgBox "VOCÊ PRECISA ESPECIFICAR OS DADOS NECESSÁRIOS PARA EFETUAR O REAJUSTE DO PREÇO", vbInformation, "Reajuste de Preço"
               Exit Sub
           End If
  
  
 If MsgBox("Confirma o reajuste da tabela com os dados informados ?", vbYesNo + vbInformation, "Reajustar Tabela") = vbYes Then
    
    cmdUpdate.Enabled = False
    cmdClose.Enabled = False
    txtFields(0).Enabled = False
    txtFields(1).Enabled = False
    datPrimaryrs.Enabled = False
    
    ProcessandoReajuste = 1
    
    ReajustaTabela
    
    ProcessandoReajuste = 0
    
    txtFields(0).Enabled = True
    txtFields(1).Enabled = True
    datPrimaryrs.Enabled = True
    cmdUpdate.Enabled = True
    cmdClose.Enabled = True
 End If
   
  Exit Sub
  
UpdateErr:
  MsgBox Err.Description
  Resume Next
End Sub
Private Sub ReajustaTabela()
On Error GoTo DKFJKSDJ

           

          '  Não apagar este bloco de codigo . Pode ser util
            Dim Conexao As New ADODB.Connection
            Dim COMANDO As New ADODB.Command
            Dim ResultadoVisao As New ADODB.Recordset
            
                        
            
            
            Conexao.ConnectionTimeout = 25
            Conexao.Provider = "sqloledb"
            Conexao.Properties("Data Source").Value = "Matriz"
            Conexao.Properties("Initial Catalog").Value = "Principal"
            Conexao.Open "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz", "sa", "sa"
            Conexao.CursorLocation = adUseClient
            Conexao.IsolationLevel = adXactReadCommitted
            Conexao.BeginTrans
            
            COMANDO.ActiveConnection = Conexao
            'Conexao.Execute "sp_who"
            
            COMANDO.CommandType = adCmdUnknown
            
            cSql = IIf(codigogrupo > 0, " and grupo='" & codigogrupo & "'", "") & IIf(codigosubgrupo > 0, " And subgrupo ='" & codigosubgrupo & "'", "") & IIf(CodigoFornecedor > 0, " and codigoforn='" & CodigoFornecedor & "'", "")
            DoEvents
            
            status = "Criando a visão para atualização de Preço...Aguarde !!!"
            
            COMANDO.CommandText = "select * from " & IIf(CodigoFornecedor = 0, " visao_para_reajuste ", " visao_para_reajuste2 ") & "where loja=" & Form1.lojaAtual.Recordset!codigo & cSql
            
            ResultadoVisao.ActiveConnection = Conexao
            ResultadoVisao.MaxRecords = 0
            ResultadoVisao.LockType = adLockBatchOptimistic
            ResultadoVisao.CursorLocation = adUseClient
            Set ResultadoVisao = COMANDO.Execute
            status = "Visão criada . Efetuado atualização solicitada"
            COMANDO.CommandType = adCmdStoredProc
            
            
            'With ResultadoVisao
            
                 'If ResultadoVisao.RecordCount <= 0 Then
                 '      MsgBox UCase("Não existem produtos que satisfação ao criterio especificado"), vbInformation, "Atualização de Preços"
                 '     grupoatual = "": DataCombo1 = "": DataCombo2 = "": status = "": percentual = 0: codigogrupo = 0: codigosubgrupo = 0: CodigoFornecedor = 0
                 '     Exit Sub
                 'End If
                 
                 ResultadoVisao.MoveFirst
                 
                 If ResultadoVisao.EOF = True And ResultadoVisao.BOF = True Then
                    MsgBox UCase("Não existem produtos que satisfação ao criterio especificado"), vbInformation, "Atualização de Preços"
                    grupoatual = "": DataCombo1 = "": DataCombo2 = "": status = "": percentual = 0: codigogrupo = 0: codigosubgrupo = 0: CodigoFornecedor = 0
                    Exit Sub
                 End If
                 While Not ResultadoVisao.EOF
                        DoEvents
                        
                        status = "Atualizando Item " & ResultadoVisao!CHAVEUNICA & " - " & ResultadoVisao!Nome
                        
                        Conexao.Execute "sp_atualizapreco (" & CCur(percentual) & "," & ResultadoVisao!CHAVEUNICA & "," & datPrimaryrs.Recordset!CHAVEUNICA & ")"
                         
                   
                         
                        If Conexao.Errors.Count > 0 Then
                           GoTo ERROS
                        End If
                        
                       ResultadoVisao.MoveNext
                       
                       
                       
                Wend
ERROS:
                If Conexao.Errors.Count = 0 Then
                   Conexao.CommitTrans
                   status = "ATUALIZAÇÃO CONCLUIDA"
                Else
                   Conexao.RollbackTrans
                   status = "NÃO FOI POSSIVEL CONCLUIR A ATUALIZAÇÃO. FAVOR TENTAR NOVAMENTE."
                End If
                grupoatual = ""
                DataCombo1 = ""
                DataCombo2 = ""
                percentual = 0
            'End With
            
Exit Sub
DKFJKSDJ:
            MsgBox Err.Description
            Resume Next
            
End Sub
Function VerSeTemGrade(nCodigoProduto As String) As Integer
            With tabeladegrades.Recordset
                 tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & nCodigoProduto & "'"
                 tabeladegrades.Refresh
      
         
                 If tabeladegrades.Recordset.RecordCount > 0 Then
                  
                    VerSeTemGrade = tabeladegrades.Recordset.RecordCount
                 Else
                    VerSeTemGrade = 0
                 End If
                 
            End With
             

End Function


Private Sub cmdClose_Click()
  Unload Me
End Sub

 
Private Sub grupoatual_LostFocus()
        On Error GoTo dfkjdfjk
         If Len(Trim(grupoatual)) > 0 And Trim(grupoatual) <> "TODOS" Then
            With Grupo.Recordset
                 .MoveFirst
                 .Find ("descricao='" & grupoatual & "'")
                 If .EOF Then
                    MsgBox "Grupo não cadastrado!", vbInformation, "Grupo"
                    grupoatual.SetFocus
                 Else
                    codigogrupo = !codigo
                 End If
            End With
         Else
              grupoatual = "TODOS"
              codigogrupo = 0
         End If
            
            
            
            Exit Sub
dfkjdfjk:
            MsgBox Err.Description & " grupoatual_LostFocus"
            Resume Next
End Sub

Private Sub Label3_Click()
 If dbgrid3.Top = 4020 Then
               dbgrid3.Top = 90
               dbgrid3.Height = 6120
            Else
               dbgrid3.Top = 4020
               dbgrid3.Height = 2175
            End If
            dbgrid3.ReBind
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(2).SetFocus
            End If
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
               txtFields(2).SetFocus
            End If
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
            If Index = 0 Then
               txtFields(1).SetFocus
            ElseIf Index = 1 Then
                    Option1.SetFocus
            ElseIf Index = 2 Then
                    
                    cmdUpdate.SetFocus
            End If
            End If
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
            End If
End Sub
