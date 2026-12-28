VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form MudarPreco 
   BackColor       =   &H00D1E0E2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tabela de Preço "
   ClientHeight    =   6975
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10500
   Icon            =   "MudarPreco.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6975
   ScaleWidth      =   10500
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Movimentação de Estoque - F9"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   460
      Left            =   2700
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   6255
      Width           =   1320
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Posição de Estoque - F10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   460
      Left            =   1260
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   6255
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - Esc"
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
      Left            =   8640
      Picture         =   "MudarPreco.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   6015
      Width           =   1095
   End
   Begin VB.Frame fraPrecos 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Tabela de Preços"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7360
      TabIndex        =   17
      Top             =   120
      Width           =   2895
      Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
         Bindings        =   "MudarPreco.frx":28FC
         Height          =   315
         Left            =   120
         TabIndex        =   18
         Top             =   280
         Width           =   2640
         _ExtentX        =   4657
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
   End
   Begin VB.Frame fraProdutos 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Consulta de produtos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2670
      Left            =   120
      TabIndex        =   6
      Top             =   840
      Width           =   5295
      Begin VB.TextBox Text3 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1155
         TabIndex        =   20
         Top             =   420
         Width           =   3975
      End
      Begin VB.TextBox CODFORN 
         Height          =   315
         Left            =   1155
         TabIndex        =   14
         Top             =   2160
         Width           =   495
      End
      Begin VB.TextBox CODSUBGRUPO 
         Height          =   315
         Left            =   1155
         TabIndex        =   8
         Top             =   1560
         Width           =   495
      End
      Begin VB.TextBox CODGRUPO 
         Height          =   315
         Left            =   1155
         TabIndex        =   7
         Top             =   960
         Width           =   495
      End
      Begin MSDataListLib.DataCombo grupoatual 
         Bindings        =   "MudarPreco.frx":2918
         Height          =   315
         Left            =   1635
         TabIndex        =   9
         Top             =   960
         Width           =   2565
         _ExtentX        =   4524
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "MudarPreco.frx":292C
         Height          =   315
         Left            =   1635
         TabIndex        =   10
         Top             =   1560
         Width           =   2565
         _ExtentX        =   4524
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Bindings        =   "MudarPreco.frx":2943
         Height          =   315
         Left            =   1635
         TabIndex        =   15
         Top             =   2160
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor:"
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
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   16
         Top             =   2205
         Width           =   1035
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Produto"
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
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   480
         Width           =   675
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grupo:"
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
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   12
         Top             =   1020
         Width           =   585
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Grupo:"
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
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   1620
         Width           =   975
      End
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "MudarPreco.frx":295C
      Height          =   2535
      Left            =   5520
      TabIndex        =   2
      Top             =   960
      Width           =   4755
      _ExtentX        =   8387
      _ExtentY        =   4471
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codpord"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   3465,071
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "MudarPreco.frx":2971
      Height          =   1875
      Left            =   120
      TabIndex        =   0
      Top             =   3930
      Width           =   10140
      _ExtentX        =   17886
      _ExtentY        =   3307
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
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
   Begin MSAdodcLib.Adodc itenstab2 
      Height          =   330
      Left            =   4155
      Top             =   4905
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
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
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
   Begin MSAdodcLib.Adodc grade2 
      Height          =   360
      Left            =   4155
      Top             =   4905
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
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   4155
      TabIndex        =   4
      Text            =   "S"
      Top             =   4905
      Visible         =   0   'False
      Width           =   1170
   End
   Begin MSAdodcLib.Adodc itenstabpreco 
      Height          =   360
      Left            =   4155
      Top             =   4905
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
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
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
      Height          =   360
      Left            =   4155
      Top             =   4905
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
   Begin MSAdodcLib.Adodc data10 
      Height          =   330
      Left            =   4155
      Top             =   4905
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
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   4155
      Top             =   4905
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
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   4155
      TabIndex        =   1
      Top             =   4905
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox chaveidprod 
      DataField       =   "Codigo"
      DataSource      =   "data10"
      Height          =   300
      Left            =   4155
      TabIndex        =   3
      Top             =   4905
      Visible         =   0   'False
      Width           =   900
   End
   Begin MSAdodcLib.Adodc fornecedor 
      Height          =   330
      Left            =   4680
      Top             =   4920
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
      RecordSource    =   "SELECT * from fornecedores where codigo=null order by nome"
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
      Left            =   4680
      Top             =   4920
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
   Begin MSAdodcLib.Adodc Grupo 
      Height          =   330
      Left            =   4320
      Top             =   4920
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
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   810
      Left            =   420
      Picture         =   "MudarPreco.frx":298E
      Top             =   6000
      Width           =   3765
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   945
      Left            =   120
      TabIndex        =   21
      Top             =   5925
      Width           =   10140
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Troca Rápida de Preços de Produtos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   120
      TabIndex        =   19
      Top             =   240
      Width           =   6315
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      DataField       =   "nome"
      DataSource      =   "data10"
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
      Height          =   345
      Left            =   120
      TabIndex        =   5
      Top             =   3585
      Width           =   10160
   End
End
Attribute VB_Name = "MudarPreco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ncodproduto As Double

Private Sub chaveidprod_Change()
On Error GoTo erkjek
        If data10.Recordset.RecordCount > 0 Then
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
        Else
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
        End If
            gradedeprodutos.Columns(0).Width = 1400
            gradedeprodutos.Columns(1).Visible = False
            gradedeprodutos.Columns(2).Width = 1500
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1000
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1200
            gradedeprodutos.Columns(7).Width = 1600
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Visible = False
            gradedeprodutos.Refresh
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
    RelPosEst.TIPO = "MOVIESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command5_Click()
    RelPosEst.TIPO = "POSESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub DBGRID5_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   gradedeprodutos.SetFocus
   SendKeys "{home}"
End If
If KeyAscii = 13 Then
   gradedeprodutos.SetFocus
   SendKeys "{right}"
End If
If KeyAscii = vbKeyBack Then
   Text3.SetFocus
End If
End Sub


Private Sub DBGRID5_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skskjd
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 1400
            gradedeprodutos.Columns(1).Visible = False
            gradedeprodutos.Columns(2).Width = 1500
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1000
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1200
            gradedeprodutos.Columns(7).Width = 1600
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Visible = False
            gradedeprodutos.Refresh
Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo skskjd

    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    itenstabpreco.Refresh
    
    CODGRUPO.Text = "0"
    grupoatual.Text = "TODOS"
    CODSUBGRUPO.Text = "0"
    DataCombo1 = "TODOS"
    CODFORN.Text = "0"
    DataCombo2 = "TODOS"
    Grupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
    Grupo.Refresh
    
    If Text1 = "S" Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
        tabeladepreco.Refresh
        If tabeladepreco.Recordset.RecordCount = 0 Then
           MsgBox "Não existe tabela de Preço.", vbCritical
           Unload Me
           Exit Sub
        Else
           tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
           TABELAATIVA = tabeladepreco.Recordset!chaveunica
           tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CHAVEUNICA IS NULL"
           tabeladegrades.Refresh
           gradedeprodutos.Columns(0).Width = 1400
           gradedeprodutos.Columns(1).Visible = False
           gradedeprodutos.Columns(2).Width = 1500
           gradedeprodutos.Columns(3).Width = 1500
           gradedeprodutos.Columns(4).Width = 1000
           gradedeprodutos.Columns(5).Width = 1000
           gradedeprodutos.Columns(6).Width = 1200
           gradedeprodutos.Columns(7).Width = 1600
           gradedeprodutos.Columns(7).NumberFormat = "0.00 "
           gradedeprodutos.Columns(7).Alignment = dbgRight
           gradedeprodutos.Columns(8).Visible = False
           gradedeprodutos.Refresh
        End If
        Text3.SetFocus
    Else
        Text1 = "S"
    End If

Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
On Error GoTo skskjd
If KeyAscii = 27 Then
    Text3.Text = ""
    KeyAscii = 0
    Text3.SetFocus
    Exit Sub
End If

If KeyAscii = 13 Or KeyAscii >= 32 Then
If gradedeprodutos.Col = 7 Then
    
  If KeyAscii = 13 Then
     nValor = tabeladegrades.Recordset!preço
  Else
     nValor = Chr(KeyAscii)
  End If
   SendKeys "{end}"
   Text1 = "N"
   digitarpreco.Preco = nValor
   digitarpreco.Show 1
    
   nRet = digitarpreco.Preco
   nRetMudarPreco = MsgBox("Deseja repetir o preço ?", vbYesNo, "Repetir Preço")
   With tabeladegrades.Recordset
      While Not .EOF
         itenstabpreco.RecordSource = "select chaveunica,precovenda,CODIGO from itenstabelapreco where codigoproduto=" & tabeladegrades.Recordset!chaveunica & " AND CODIGO=" & TABELAATIVA
         itenstabpreco.Refresh
         itenstabpreco.Recordset!precovenda = nRet
         itenstabpreco.Recordset.Update
         If nRetMudarPreco = vbNo Then
            .MoveLast
         End If
         .MoveNext
      Wend
   End With
   tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
   tabeladegrades.Refresh
   KeyAscii = 0
   If itenstabpreco.Recordset.RecordCount > 0 Then
      nLinhaAtual = gradedeprodutos.Row
      For i = 0 To nLinhaAtual
         SendKeys "{down}"
      Next
      SendKeys "{right}" + "{right}" + "{right}" + "{right}"
      KeyAscii = 0
      tabeladegrades.Refresh
      gradedeprodutos.Columns(0).Width = 1400
      gradedeprodutos.Columns(1).Visible = False
      gradedeprodutos.Columns(2).Width = 1500
      gradedeprodutos.Columns(3).Width = 1500
      gradedeprodutos.Columns(4).Width = 1000
      gradedeprodutos.Columns(5).Width = 1000
      gradedeprodutos.Columns(6).Width = 1200
      gradedeprodutos.Columns(7).Width = 1600
      gradedeprodutos.Columns(7).NumberFormat = "0.00 "
      gradedeprodutos.Columns(7).Alignment = dbgRight
      gradedeprodutos.Columns(8).Visible = False
      gradedeprodutos.Refresh
   End If
End If
End If




Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
   Produto = ""
   Produto.SetFocus
End If
End Sub

Function CriaPrecosDaTabela(nCodigoProdutoGrade As Double) As Integer
On Error GoTo dkdfkj

grade2.RecordSource = "select * from itensgradeproduto where codigo=" & nCodigoProdutoGrade
grade2.Refresh
If grade2.Recordset.RecordCount > 0 Then
   With grade2.Recordset
        .MoveFirst
        While Not .EOF
                  nChaveunica = !chaveunica
                  With itenstabpreco.Recordset
                       itenstab2.RecordSource = "select chaveunica from itenstabelapreco  where codigoproduto=" & nChaveunica & " and codigo=" & Val(TABELAATIVA)
                       itenstab2.Refresh
                       If itenstab2.Recordset.RecordCount = 0 Then
                          .AddNew
                          !CodigoProduto = nChaveunica
                          !precovenda = 0
                          !Codigo = Val(TABELAATIVA)
                       .Update
                       End If
                  End With
                  .MoveNext
        Wend
   End With
End If
CriaPrecos = 0

Exit Function
dkdfkj:
MsgBox Err.Description
Resume Next
End Function

Private Sub tabelaPrecoAtiva_Change()
On Error GoTo skjsdjksd
    If Not tabeladegrades.Recordset.EOF Then
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 1400
            gradedeprodutos.Columns(1).Visible = False
            gradedeprodutos.Columns(2).Width = 1500
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1000
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1200
            gradedeprodutos.Columns(7).Width = 1600
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Visible = False
            gradedeprodutos.Refresh
    End If
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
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
        gradedeprodutos.SetFocus
     End If
        
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
If KeyAscii = 27 Then
    Command1_Click
    Exit Sub
End If

If KeyAscii = 13 Then
    ncodproduto = 0
    If Trim(Text3.Text) Like "*#*" And InStr(1, Text3.Text, " ") = 0 Then
          tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & Text3.Text & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
          tabeladegrades.Refresh
          If tabeladegrades.Recordset.RecordCount > 0 Then
             ncodproduto = tabeladegrades.Recordset!Codigo
          Else
             If tabeladegrades.Recordset.RecordCount = 0 Then
               tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & Val(Text3.Text) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
               tabeladegrades.Refresh
                If tabeladegrades.Recordset.RecordCount > 0 Then
                   ncodproduto = tabeladegrades.Recordset!Codigo
                Else
                   If tabeladegrades.Recordset.RecordCount = 0 Then
                      tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & Val(Text3.Text) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                      tabeladegrades.Refresh
                      If tabeladegrades.Recordset.RecordCount > 0 Then
                         ncodproduto = tabeladegrades.Recordset!Codigo
                      Else
                         If tabeladegrades.Recordset.RecordCount = 0 Then
                            If Len(Trim(Text3.Text)) < 10 Then
                               data10.RecordSource = "select chaveunica AS CheveProd, Codigo AS codpord,* from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and codigo=" & Val(Text3.Text)
                               data10.Refresh
                               With data10.Recordset
                                   If .RecordCount = 0 Then
                                          MsgBox "Produto não Localizado", vbCritical, "DinnamuS - Preços"
                                          Exit Sub
                                   End If
                                   If data10.Recordset!bloqueado = True Then
                                          MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                          Exit Sub
                                   End If
                                   Dim nCodigoProdutosgrade As Double
                                   nCodigoProdutosgrade = data10.Recordset!chaveunica
                                   grade2.RecordSource = "SELECT CHAVEUNICA FROM ITENSGRADEPRODUTO WHERE CODIGO=" & nCodigoProdutosgrade
                                   grade2.Refresh
                                   If tabeladegrades.Recordset.RecordCount <> grade2.Recordset.RecordCount Then
                                      'nRet = CriaPrecosDaTabela(data10.Recordset!chaveunica)
                                      tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE  itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY itensgradeproduto.cor,itensgradeproduto.chaveunica"
                                      tabeladegrades.Refresh
                                   End If
                                   gradedeprodutos.Columns(0).Width = 1400
                                   gradedeprodutos.Columns(1).Visible = False
                                   gradedeprodutos.Columns(2).Width = 1500
                                   gradedeprodutos.Columns(3).Width = 1500
                                   gradedeprodutos.Columns(4).Width = 1000
                                   gradedeprodutos.Columns(5).Width = 1000
                                   gradedeprodutos.Columns(6).Width = 1200
                                   gradedeprodutos.Columns(7).Width = 1600
                                   gradedeprodutos.Columns(7).NumberFormat = "0.00 "
                                   gradedeprodutos.Columns(7).Alignment = dbgRight
                                   gradedeprodutos.Columns(8).Visible = False
                                   SendKeys "{DOWN}"
                                   gradedeprodutos.SetFocus
                                   Exit Sub
                               End With
                            End If
                         End If
                      End If
                   End If
                End If
             End If
        End If
        TECLAENTER = "N"
        SendKeys "{DOWN}"
    End If
    
    If Val(ncodproduto) > 0 Then
        data10.RecordSource = "select chaveunica AS CheveProd, Codigo AS codpord,* from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and chaveunica=" & ncodproduto & " ORDER BY nome"
        data10.Refresh
        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
        tabeladegrades.Refresh
        gradedeprodutos.Columns(0).Width = 1400
        gradedeprodutos.Columns(1).Visible = False
        gradedeprodutos.Columns(2).Width = 1500
        gradedeprodutos.Columns(3).Width = 1500
        gradedeprodutos.Columns(4).Width = 1000
        gradedeprodutos.Columns(5).Width = 1000
        gradedeprodutos.Columns(6).Width = 1200
        gradedeprodutos.Columns(7).Width = 1600
        gradedeprodutos.Columns(7).NumberFormat = "0.00 "
        gradedeprodutos.Columns(7).Alignment = dbgRight
        gradedeprodutos.Columns(8).Visible = False
        gradedeprodutos.Refresh
        Exit Sub
    End If
    If Val(ncodproduto) = 0 Then
        If Val(Trim(CODFORN.Text)) <> 0 Then
              strSQL = "SELECT cadproduto.chaveunica AS CheveProd, cadproduto.loja AS LojaProd, cadproduto.Codigo AS codpord, cadproduto.nome, cadproduto.grupo, " & _
                       "cadproduto.subgrupo, Fornecedores.idunico, Fornecedores.CODIGO AS CodFornc, Fornecedores.NOME AS nomeFornec " & _
                       "FROM cadproduto INNER JOIN forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo INNER JOIN " & _
                       "Fornecedores ON forneceproduto.codigoforn = Fornecedores.idunico " & _
                       "WHERE cadproduto.nome like '" & Text3 & "%' AND cadproduto.loja = " & Form1.lojaAtual.Recordset!Codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & IIf(Val(CODFORN) = 0, " ", " AND Fornecedores.CODIGO=" & CODFORN) & _
                       " ORDER BY nome"
        Else
              strSQL = "SELECT chaveunica AS CheveProd, loja AS LojaProd, Codigo AS codpord, nome, grupo, subgrupo " & _
                       "FROM  cadproduto WHERE cadproduto.nome like '" & Text3 & "%' AND cadproduto.loja = " & Form1.lojaAtual.Recordset!Codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & _
                       " ORDER BY nome"
        End If
        data10.RecordSource = strSQL
        data10.Refresh
        If data10.Recordset.RecordCount <= 0 Then
            data10.RecordSource = "SELECT * FROM cadproduto WHERE codigo<0"
            data10.Refresh
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 1400
            gradedeprodutos.Columns(1).Visible = False
            gradedeprodutos.Columns(2).Width = 1500
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1000
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1200
            gradedeprodutos.Columns(7).Width = 1600
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Visible = False
            gradedeprodutos.Refresh
        Else
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 1400
            gradedeprodutos.Columns(1).Visible = False
            gradedeprodutos.Columns(2).Width = 1500
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1000
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1200
            gradedeprodutos.Columns(7).Width = 1600
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Visible = False
            gradedeprodutos.Refresh
        End If
    End If
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DKJGFKJ
If KeyCode = vbKeyDown Then

    DBGRID5.SetFocus
    SendKeys "{Home}"

End If
Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
      fornecedor.Refresh
      With fornecedor.Recordset
           If .RecordCount = 0 Then
              MsgBox "Fornecedor não encontrado", vbInformation, "Consulta aos Fornecedores"
              CODFORN = ""
           Else
              DataCombo2 = !nome
              codfornreal = !idunico
              Command1.SetFocus
              
           End If
      End With
   Else
      DataCombo2.SetFocus
   End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODSUBGRUPO_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !chaveunica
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

Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !chaveunica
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

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
        CODFORN.SetFocus
    Else
      With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !Codigo
                      CODFORN.SetFocus
                   End If
                End If
      End With
    End If
End If
Exit Sub
dfkjfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_LostFocus()
If Len(Trim(DataCombo1)) = 0 Then
    DataCombo1 = "TODOS"
    CODSUBGRUPO = 0
End If
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       DBGRID5.SetFocus
       SendKeys "{right}"
       Else
       fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME='" & DataCombo2 & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
       fornecedor.Refresh
       With fornecedor.Recordset
            If .RecordCount = 0 Then
                MsgBox "Fornecedor não cadastrado", vbInformation, "Consulta aos Fornecedores"
                DataCombo2 = ""
            Else
                CODFORN = !Codigo
                codfornreal = !idunico
                DBGRID5.SetFocus
                SendKeys "{right}"
            End If
       End With
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdkj
If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
   fornecedor.Refresh
   Exit Sub
End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_LostFocus()
If Len(Trim(DataCombo2)) = 0 Then
    DataCombo2 = "TODOS"
End If
End Sub

Private Sub grupoatual_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(grupoatual)) = 0 Or Trim(grupoatual) = "TODOS" Then
      grupoatual = "TODOS"
      CODGRUPO = 0
      CODSUBGRUPO.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("DESCRICAO='" & grupoatual & "'")
                If .EOF Then
                   MsgBox "Grupo não encontrado", vbInformation, "Consulta de Grupo"
                   grupoatual = ""
                Else
                   CODGRUPO = !Codigo
                   CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub


Private Sub CODSUBGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfgkjdf

If KeyAscii = 13 Then
   If Len(Trim(CODSUBGRUPO)) = 0 Or Val(CODSUBGRUPO) = 0 Then
      DataCombo1.SetFocus
   Else
      With subgrupo.Recordset
               If .RecordCount > 0 Then
                  .MoveFirst
                  .Find ("codigo='" & CODSUBGRUPO & "'")
                  If .EOF Then
                     MsgBox "Sub-Grupo não encontrado", vbInformation, "Consulta do Sub-Grupo"
                     CODSUBGRUPO = ""
                  Else
                    DataCombo1 = !descricao
                    CODFORN.SetFocus
                  End If
               End If
      End With
   End If
End If

Exit Sub
dkjfgkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   If Len(Trim(CODGRUPO)) = 0 Or Val(CODGRUPO) = 0 Then
       grupoatual.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODGRUPO) & "'")
                If .EOF Then
                    MsgBox "Grupo não cadastrado", vbInformation, "Consulta de Grupo"
                    CODGRUPO = ""
                Else
                    grupoatual = !descricao
                    CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub

