VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form ConversaoRadisco 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Conversão Radisco"
   ClientHeight    =   1410
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7260
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1410
   ScaleWidth      =   7260
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command6 
      Caption         =   "&Contas a Pagar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4740
      TabIndex        =   5
      Top             =   720
      Width           =   2295
   End
   Begin VB.CommandButton Command5 
      Caption         =   "&Contas a Receber"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2445
      TabIndex        =   4
      Top             =   720
      Width           =   2295
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Grupo/Subgupo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4740
      TabIndex        =   3
      Top             =   105
      Width           =   2295
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Produtos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   135
      TabIndex        =   2
      Top             =   720
      Width           =   2295
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fornecedor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2445
      TabIndex        =   1
      Top             =   105
      Width           =   2295
   End
   Begin MSAdodcLib.Adodc clientes 
      Height          =   330
      Left            =   465
      Top             =   780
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from clientes"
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
   Begin VB.CommandButton Command1 
      Caption         =   "&Clientes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   150
      TabIndex        =   0
      Top             =   105
      Width           =   2295
   End
   Begin MSAdodcLib.Adodc rclientes 
      Height          =   330
      Left            =   465
      Top             =   1065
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
      CommandType     =   2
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "GEN_CLIENTES"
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
   Begin MSAdodcLib.Adodc rclientestipo 
      Height          =   330
      Left            =   465
      Top             =   1365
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "rclientestipo"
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
      Left            =   2835
      Top             =   780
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from fornecedores"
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
   Begin MSAdodcLib.Adodc rfornecedor 
      Height          =   330
      Left            =   2790
      Top             =   1860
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
      CommandType     =   2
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "GEN_FORNECEDOR"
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
   Begin MSAdodcLib.Adodc cadproduto 
      Height          =   330
      Left            =   7440
      Top             =   810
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto"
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
   Begin MSAdodcLib.Adodc itensgradeproduto 
      Height          =   330
      Left            =   7455
      Top             =   1170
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto"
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
   Begin MSAdodcLib.Adodc itenstabelapreco 
      Height          =   330
      Left            =   7455
      Top             =   1545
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itenstabelapreco"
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
   Begin MSAdodcLib.Adodc rprodutos 
      Height          =   330
      Left            =   7455
      Top             =   2640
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
      CommandType     =   2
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "GEN_PRODUTOS"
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
   Begin MSAdodcLib.Adodc grupo 
      Height          =   330
      Left            =   5190
      Top             =   750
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grupo"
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
      Left            =   5190
      Top             =   1920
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from subgrupo"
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
   Begin MSAdodcLib.Adodc rplano 
      Height          =   330
      Left            =   5220
      Top             =   1470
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
      CommandType     =   2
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "PROD_PLANO_CONTAS"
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
      Height          =   330
      Left            =   7455
      Top             =   1860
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from tabeladepreco"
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
   Begin MSAdodcLib.Adodc forneceproduto 
      Height          =   330
      Left            =   7455
      Top             =   2175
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from forneceproduto"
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
   Begin MSAdodcLib.Adodc areceber 
      Height          =   330
      Left            =   555
      Top             =   3285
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from areceber"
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
      Left            =   570
      Top             =   3645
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from baixarec"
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
   Begin MSAdodcLib.Adodc RDUPLICATAS 
      Height          =   330
      Left            =   585
      Top             =   4020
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
      CommandType     =   2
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "CTREC_DUPLICATAS"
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
   Begin MSAdodcLib.Adodc RPARCELAS 
      Height          =   330
      Left            =   585
      Top             =   4365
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
   Begin MSAdodcLib.Adodc apagar 
      Height          =   330
      Left            =   3165
      Top             =   3300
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from apagar"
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
   Begin MSAdodcLib.Adodc baixapag 
      Height          =   330
      Left            =   3180
      Top             =   3660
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from baixapag"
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
   Begin MSAdodcLib.Adodc RDUPLICATASAP 
      Height          =   330
      Left            =   3210
      Top             =   4035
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
      CommandType     =   2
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "CTPG_DUPLICATAS"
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
   Begin MSAdodcLib.Adodc RPARCELASAP 
      Height          =   330
      Left            =   3195
      Top             =   4380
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
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Password="""";Data Source=SGC_CORPORE.MDB;Persist Security Info=True"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
End
Attribute VB_Name = "ConversaoRadisco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo skdjskd

Clientes.Refresh
rclientes.Refresh
'rclientestipo.Refresh


If MsgBox("Confirma a conversão dos Clientes ?", vbYesNo, "Conversão") = vbYes Then
   With rclientes.Recordset
        .MoveFirst
        While Not .EOF
                  Me.Caption = "Cliente " & !nome
                  Clientes.Recordset.AddNew
                  Clientes.Recordset!codigo = !id_cliente
                  Clientes.Recordset!Loja = 1
                  Clientes.Recordset!nome = !nome
                  Clientes.Recordset!apelido = !apelido
                  Clientes.Recordset!nasc = !data_nascimento
                  Clientes.Recordset!sexo = !sexo
                  
                  Clientes.Recordset!CPF = IIf(IsNull(!cnpj_cpf), "", !cnpj_cpf)
                  Clientes.Recordset!rg = !ie_rg & "/" & !orgao_emissor
                  Clientes.Recordset!naturalidade = !naturalidade
                  Clientes.Recordset!estadocivil = !estado_civil
                  Clientes.Recordset!conjuge = !nome_conjuge
                  Clientes.Recordset!ondetrabalha = !empresa
                  Clientes.Recordset!salarioatual = !salario
                  Clientes.Recordset!endereco = !endereco & " " & !complemento
                  Clientes.Recordset!uf = !uf
                  Clientes.Recordset!dataad = !DATA_INCLUSAO
                  Clientes.Recordset!bairro = !bairro
                  Clientes.Recordset!Cidade = !Cidade
                  Clientes.Recordset!cargo = !profissao
                  Clientes.Recordset!refer1 = !NOME_REFERENCIA_1
                  Clientes.Recordset!foner1 = !FONE_REFERENCIA_1
                  
                  Clientes.Recordset!fone1 = !FONE_RESIDENCIAL
                  Clientes.Recordset!celular = !FONE_CELULAR
                  
                  
                  rclientestipo.RecordSource = "select * from gen_clientes_tipo_credito where id_cliente=" & !id_cliente
                  rclientestipo.Refresh
                  With rclientestipo.Recordset
                       If .RecordCount > 0 Then
                          Clientes.Recordset!limite = !limite
                          Clientes.Recordset!Bloqueio = IIf(!bloqueio_manual = "N" Or IsNull(!bloqueio_manual), 0, 1)
                          Clientes.Recordset!obs = !observacao & " " & rclientes.Recordset!email
                       End If
                  End With
                  
                  Clientes.Recordset.Update
                                   
                  .MoveNext
                  DoEvents
        Wend
        MsgBox rclientes.Recordset.RecordCount & " Clientes convertidos!!!!", vbInformation
   
   End With


End If




Exit Sub
skdjskd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo skdjskd

fornecedor.Refresh
rfornecedor.Refresh
'rclientestipo.Refresh


If MsgBox("Confirma a conversão dos Fornecedores ?", vbYesNo, "Conversão") = vbYes Then
   With rfornecedor.Recordset
        .MoveFirst
        While Not .EOF
                  Me.Caption = "Cliente " & !nome
                  fornecedor.Recordset.AddNew
                  
                  fornecedor.Recordset!codigo = !id_fornecedor
                  fornecedor.Recordset!Loja = 1
                  fornecedor.Recordset!nome = !nome
                  
                  
                  fornecedor.Recordset!endereco = !endereco
                  fornecedor.Recordset!uf = !estado
                  fornecedor.Recordset!dataad = !DATA_INCLUSAO
                  fornecedor.Recordset!bairro = !bairro
                  fornecedor.Recordset!Cidade = !Cidade
             
                  
                  
                  fornecedor.Recordset!fone1 = !telefone
                  fornecedor.Recordset!fone2 = !telefone2
                  fornecedor.Recordset!celular = !fax
                  fornecedor.Recordset!refer1 = !contato
                  fornecedor.Recordset!refer2 = !email
                  
                  fornecedor.Recordset.Update
                                   
                  .MoveNext
        Wend
        MsgBox rfornecedor.Recordset.RecordCount & " Fornecedores convertidos!!!!", vbInformation
   
   End With


End If




Exit Sub
skdjskd:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command3_Click()
On Error GoTo skdjskdjsk

rprodutos.Refresh
cadproduto.Refresh
itensgradeproduto.Refresh
itenstabelapreco.Refresh
forneceproduto.Refresh

'cCodbarraint = "789" & Repli("0", 9 - Len(Trim(!CHAVEUNICA))) & Trim(Str(!CHAVEUNICA))
                        'cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
                        
tabeladepreco.Refresh
With tabeladepreco.Recordset
     .AddNew
     !codigo = 1
     !Descricao = "PRECO"
     !Loja = 1
     .Update
     nCodigoTabela = !CHAVEUNICA
End With

With rprodutos.Recordset
     .MoveFirst
     While Not .EOF
     
               With cadproduto.Recordset
                    .AddNew
                    !Loja = 1
                    !feito = 1
                    !codigo = rprodutos.Recordset!id_produto
                    !tributaçãoicms = 1
                    !codaliquota = "01"
                    !percentualdeicms = 17
                    !nome = rprodutos.Recordset!Descricao
                    !nomeimpresso = rprodutos.Recordset!descricao_fiscal
                    !unidade = "UN"
                    cPLano = rprodutos.Recordset!id_plano_contas
                    If Len(Trim(cPLano)) = 7 Then
                    
                    
                       grupo.RecordSource = "select * from grupo where descricao like '%" & cPLano & "%'"
                       grupo.Refresh
                       
                       With grupo.Recordset
                            If .RecordCount > 0 Then
                               cadproduto.Recordset!grupo = !codigo
                            End If
                       End With
                    Else
                       subgrupo.RecordSource = "select * from subgrupo where descricao like '%" & cPLano & "%'"
                       subgrupo.Refresh
                       
                       With subgrupo.Recordset
                            If .RecordCount > 0 Then
                               cadproduto.Recordset!subgrupo = !codigo
                               cadproduto.Recordset!idsubgrupo = !CHAVEUNICA
                               grupo.RecordSource = "select * from grupo where chaveunica=" & subgrupo.Recordset!CODGRUPO
                               grupo.Refresh
                               With grupo.Recordset
                                   If .RecordCount > 0 Then
                                     cadproduto.Recordset!grupo = !codigo
                                  End If
                               End With
                               
                            End If
                            
                       End With
                    
                    
                    End If
                    
                    !DATACAD = rprodutos.Recordset!DATA_INCLUSAO
                    .Update
                    
                    With itensgradeproduto.Recordset
                          .AddNew
                          !estoqueinicial = 0
                          !codigo = cadproduto.Recordset!CHAVEUNICA
                          !Loja = 1
                          !jafeito = "S"
                          .Update
                          cCodbarraint = "789" & Repli("0", 9 - Len(Trim(!CHAVEUNICA))) & Trim(str(!CHAVEUNICA))
                          cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
                          !codbarraint = cCodbarraint
                          .Update
                    End With
                    With itenstabelapreco.Recordset
                         .AddNew
                         !codigo = nCodigoTabela
                         !codigoproduto = itensgradeproduto.Recordset!CHAVEUNICA
                         !precovenda = rprodutos.Recordset!preco_venda
                         .Update
                    End With
                    
                    fornecedor.RecordSource = "select * from fornecedores where codigo=" & rprodutos.Recordset!id_fornecedor
                    fornecedor.Refresh
                    If fornecedor.Recordset.RecordCount > 0 Then
                       With forneceproduto.Recordset
                            .AddNew
                            !codigoforn = fornecedor.Recordset!idunico
                            !codigo = cadproduto.Recordset!CHAVEUNICA
                            .Update
                       End With
                    End If
                    
            
                    
                    Me.Caption = rprodutos.Recordset!Descricao
                    
                    
               End With
               
     
               .MoveNext
     Wend
    MsgBox rprodutos.Recordset.RecordCount & " produtos convertidos!!!!", vbInformation
End With




Exit Sub
skdjskdjsk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command4_Click()
On Error GoTo skdskj

rplano.Refresh
grupo.Refresh
subgrupo.Refresh

With rplano.Recordset
     .MoveFirst
     cCabeca = ""
     While Not .EOF
     
               
               If Len(Trim(!id_plano_contas)) = 7 Then
                   With grupo.Recordset
                        .AddNew
                        !codigo = rplano.Recordset!id_lancamento
                        !Descricao = rplano.Recordset!Descricao & "-" & rplano.Recordset!id_plano_contas
                        !Loja = 1
                        .Update
                   End With
               End If
               If Len(Trim(!id_plano_contas)) > 7 Then
                   nCodigobusca = Left(!id_plano_contas, 7)
 
                   grupo.RecordSource = "select * from grupo where descricao like '%" & nCodigobusca & "'"
                   grupo.Refresh
                   With grupo.Recordset
                        
                        If .RecordCount > 0 Then
                           With subgrupo.Recordset
                                .AddNew
                                !codigo = rplano.Recordset!id_lancamento
                                !CODGRUPO = grupo.Recordset!CHAVEUNICA
                                !Descricao = rplano.Recordset!Descricao & " - " & rplano.Recordset!id_plano_contas
                                !Loja = 1
                                .Update
                            End With
                        End If
                         
                   End With
                   
               End If
               Me.Caption = !Descricao
               .MoveNext
     Wend
     MsgBox rplano.Recordset.RecordCount & " Contas convertidas!!!!", vbInformation
End With



Exit Sub
skdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command5_Click()
On Error GoTo sdkjasdkajs


areceber.Refresh
RDUPLICATAS.Refresh
baixarec.Refresh
Me.Enabled = False
With RDUPLICATAS.Recordset
     .MoveFirst
     While Not .EOF
               
               RPARCELAS.RecordSource = "SELECT * FROM CTREC_PARCELAS_DUPLICATA WHERE ID_DUPLICATA=" & RDUPLICATAS.Recordset!ID_DUPLICATA
               RPARCELAS.Refresh
               With RPARCELAS.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       nParcela = 1
                       While Not .EOF
                             With areceber.Recordset
                                  .AddNew
                                  !TITULO = RDUPLICATAS.Recordset!numero_duplicata
                                  !digito = nParcela
                                  !Loja = 1
                                  If Year(RPARCELAS.Recordset!data_EMISSAO) < 1980 Or Year(RPARCELAS.Recordset!data_EMISSAO) > 2004 Then
                                      Me.Enabled = True
                                      MsgBox "Data Incorreta no Cadastro. O conversor substituira pelo ano Corrente. Favor anotar os Dados para Efetuar a Alteracao." & vbCrLf & vbCrLf & vbCrLf & "DUPLICATA Nº " & RDUPLICATAS.Recordset!numero_duplicata & " PARCELA " & nParcela & " DATA EMISSAO " & (RPARCELAS.Recordset!data_EMISSAO)
                                      Me.Enabled = False
                                     !emissao = Day(RPARCELAS.Recordset!data_EMISSAO) & "/" & Month(RPARCELAS.Recordset!data_EMISSAO) & "/2004"
                                  Else
                                     !emissao = RPARCELAS.Recordset!data_EMISSAO
                                  End If

                                  If Year(RPARCELAS.Recordset!data_VENCIMENTO) < 1980 Or Year(RPARCELAS.Recordset!data_VENCIMENTO) > 2010 Then
                                     Me.Enabled = True
                                     MsgBox "Data Incorreta no Cadastro. O conversor substituira pelo ano Corrente. Favor anotar os Dados para Efetuar a Alteracao." & vbCrLf & vbCrLf & vbCrLf & "DUPLICATA Nº " & RDUPLICATAS.Recordset!numero_duplicata & " PARCELA " & nParcela & " DATA VENCIMENTO " & (RPARCELAS.Recordset!data_VENCIMENTO)
                                     Me.Enabled = False
                                     !vencimento = Day(RPARCELAS.Recordset!data_VENCIMENTO) & "/" & Month(RPARCELAS.Recordset!data_VENCIMENTO) & "/2004"
                                     
                                  Else
                                     !vencimento = RPARCELAS.Recordset!data_VENCIMENTO
                                  End If
                                  

                                  !VALOR = RPARCELAS.Recordset!VALOR
                                  !codcliente = RDUPLICATAS.Recordset!id_cliente
                                  Clientes.RecordSource = "select nome from clientes where codigo=" & RDUPLICATAS.Recordset!id_cliente
                                  Clientes.Refresh
                                  With Clientes.Recordset
                                       If .RecordCount > 0 Then
                                          areceber.Recordset!nome = !nome
                                       End If
                                  End With
                                  !dataresto = !vencimento
                                  If IsNull(RPARCELAS.Recordset!data_baixa) Then
                                     !valorrestante = RPARCELAS.Recordset!VALOR
                                     !Situacao = "P"
                                     !valorrestante = RPARCELAS.Recordset!total_pagar
                                  Else
                                     
                                     If RPARCELAS.Recordset!total_pagar = 0 Then
                                        !Situacao = "Q"
                                        !valorrestante = 0
                                     ElseIf RPARCELAS.Recordset!total_pagar > 0 And RPARCELAS.Recordset!valor_pago > 0 Then
                                        !Situacao = "A"
                                        !valorrestante = RPARCELAS.Recordset!total_pagar
                                     Else
                                        !Situacao = "P"
                                        !valorrestante = RPARCELAS.Recordset!total_pagar
                                     End If
                                  End If
                                  .Update
                                  If !Situacao = "Q" Or !Situacao = "A" Then
 
                                     With baixarec.Recordset
                                          .AddNew
                                          
                                          !codigo = areceber.Recordset!codigo
                                          !TITULO = RDUPLICATAS.Recordset!numero_duplicata
                                          !digito = nParcela
                                          If Year(RPARCELAS.Recordset!data_baixa) < 1980 Or Year(RPARCELAS.Recordset!data_baixa) > 2004 Then
                                             Me.Enabled = True
                                             MsgBox "Data Incorreta no Cadastro. O conversor substituira pelo ano Corrente. Favor anotar os Dados para Efetuar a Alteracao." & vbCrLf & vbCrLf & vbCrLf & "DUPLICATA Nº " & RDUPLICATAS.Recordset!numero_duplicata & " PARCELA " & nParcela & " DATA BAIXA " & (RPARCELAS.Recordset!data_baixa)
                                             Me.Enabled = False
                                             !datapagamento = Day(RPARCELAS.Recordset!data_baixa) & "/" & Month(RPARCELAS.Recordset!data_baixa) & "/2004"
                                          Else
                                             !datapagamento = RPARCELAS.Recordset!data_baixa
                                          End If
                                          
                                          
                                          
                                          !valorpago = RPARCELAS.Recordset!valor_pago
                                          !valorjuros = RPARCELAS.Recordset!juros
                                          .Update
                                     End With
                                  End If
                             End With
                             
                             
                            .MoveNext
                            nParcela = nParcela + 1
                            Me.Caption = "Duplicata nº " & RDUPLICATAS.Recordset!numero_duplicata & " Parcela " & nParcela
                       Wend
                    End If
               End With
     
                
               .MoveNext
               
               DoEvents
     Wend
     Me.Enabled = True
    MsgBox RDUPLICATAS.Recordset.RecordCount & " Duplicatas convertidas!!!!", vbInformation
End With




Exit Sub
sdkjasdkajs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command6_Click()
On Error GoTo sdkjasdkajs


apagar.Refresh
RDUPLICATASAP.Refresh
baixapag.Refresh
Me.Enabled = False
With RDUPLICATASAP.Recordset
     .MoveFirst
     While Not .EOF
               

               RPARCELASAP.RecordSource = "SELECT * FROM CTPG_PARCELAS_DUPLICATA WHERE ID_DUPLICATA=" & RDUPLICATASAP.Recordset!ID_DUPLICATA
               RPARCELASAP.Refresh
               With RPARCELASAP.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       nParcela = 1
                       While Not .EOF
                             With apagar.Recordset
                                  .AddNew
                                  !TITULO = RDUPLICATASAP.Recordset!numero_duplicata
                                  !digito = nParcela
                                  !Loja = 1
                                  If Year(RPARCELASAP.Recordset!data_EMISSAO) < 1980 Or Year(RPARCELASAP.Recordset!data_EMISSAO) > 2004 Then
                                      Me.Enabled = True
                                      MsgBox "Data Incorreta no Cadastro. O conversor substituira pelo ano Corrente. Favor anotar os Dados para Efetuar a Alteracao." & vbCrLf & vbCrLf & vbCrLf & "DUPLICATA Nº " & RDUPLICATASAP.Recordset!numero_duplicata & " PARCELA " & nParcela & " DATA EMISSAO " & (RPARCELASAP.Recordset!data_EMISSAO)
                                      Me.Enabled = False
                                     !emissao = Day(RPARCELASAP.Recordset!data_EMISSAO) & "/" & Month(RPARCELASAP.Recordset!data_EMISSAO) & "/2004"
                                  Else
                                     !emissao = RPARCELASAP.Recordset!data_EMISSAO
                                  End If

                                  If Year(RPARCELASAP.Recordset!data_VENCIMENTO) < 1980 Or Year(RPARCELASAP.Recordset!data_VENCIMENTO) > 2010 Then
                                     Me.Enabled = True
                                     MsgBox "Data Incorreta no Cadastro. O conversor substituira pelo ano Corrente. Favor anotar os Dados para Efetuar a Alteracao." & vbCrLf & vbCrLf & vbCrLf & "DUPLICATA Nº " & RDUPLICATASAP.Recordset!numero_duplicata & " PARCELA " & nParcela & " DATA VENCIMENTO " & (RPARCELASAP.Recordset!data_VENCIMENTO)
                                     Me.Enabled = False
                                     !vencimento = Day(RPARCELASAP.Recordset!data_VENCIMENTO) & "/" & Month(RPARCELASAP.Recordset!data_VENCIMENTO) & "/2004"
                                     
                                  Else
                                     !vencimento = RPARCELASAP.Recordset!data_VENCIMENTO
                                  End If
                                  

                                  !VALOR = RPARCELASAP.Recordset!VALOR
                                  !notafiscal = RDUPLICATASAP.Recordset!numero_nf
                                  !codcliente = RDUPLICATASAP.Recordset!id_fornecedor
                                  fornecedor.RecordSource = "select nome from fornecedores where codigo=" & RDUPLICATASAP.Recordset!id_fornecedor
                                  fornecedor.Refresh
                                  With fornecedor.Recordset
                                       If .RecordCount > 0 Then
                                          apagar.Recordset!nome = !nome
                                       End If
                                  End With
                                  
                                  !dataresto = !vencimento
                                  If IsNull(RPARCELASAP.Recordset!data_baixa) Then
                                     !valorrestante = RPARCELASAP.Recordset!VALOR
                                     !Situacao = "P"
                                     !valorrestante = RPARCELASAP.Recordset!total_pagar
                                  Else
                                     
                                     If RPARCELASAP.Recordset!total_pagar = 0 Then
                                        !Situacao = "Q"
                                        !valorrestante = 0
                                     ElseIf RPARCELASAP.Recordset!total_pagar > 0 And RPARCELASAP.Recordset!valor_pago > 0 Then
                                        !Situacao = "A"
                                        !valorrestante = RPARCELASAP.Recordset!total_pagar
                                     Else
                                        !Situacao = "P"
                                        !valorrestante = RPARCELAS.Recordset!total_pagar
                                     End If
                                  End If
                                  .Update
                                  If !Situacao = "Q" Or !Situacao = "A" Then
 
                                     With baixapag.Recordset
                                          .AddNew
                                          
                                          !codigo = apagar.Recordset!codigo
                                          !TITULO = RDUPLICATASAP.Recordset!numero_duplicata
                                          !digito = nParcela
                                          If Year(RPARCELASAP.Recordset!data_baixa) < 1980 Or Year(RPARCELASAP.Recordset!data_baixa) > 2004 Then
                                             Me.Enabled = True
                                             MsgBox "Data Incorreta no Cadastro. O conversor substituira pelo ano Corrente. Favor anotar os Dados para Efetuar a Alteracao." & vbCrLf & vbCrLf & vbCrLf & "DUPLICATA Nº " & RDUPLICATAS.Recordset!numero_duplicata & " PARCELA " & nParcela & " DATA BAIXA " & (RPARCELASAP.Recordset!data_baixa)
                                             Me.Enabled = False
                                             !datapagamento = Day(RPARCELASAP.Recordset!data_baixa) & "/" & Month(RPARCELASAP.Recordset!data_baixa) & "/2004"
                                          Else
                                             !datapagamento = RPARCELASAP.Recordset!data_baixa
                                          End If
                                          
                                          
                                          
                                          !valorpago = RPARCELASAP.Recordset!valor_pago
                                          !valorjuros = RPARCELASAP.Recordset!juros
                                          .Update
                                     End With
                                  End If
                             End With
                             
                             
                            .MoveNext
                            nParcela = nParcela + 1
                            Me.Caption = "Duplicata nº " & RDUPLICATASAP.Recordset!numero_duplicata & " Parcela " & nParcela
                       Wend
                    End If
               End With
     
                
               .MoveNext
               
               DoEvents
     Wend
     Me.Enabled = True
    
End With

MsgBox RDUPLICATASAP.Recordset.RecordCount & " Duplicatas de Fornecedor convertidas!!!!", vbInformation



Exit Sub
sdkjasdkajs:
MsgBox Err.Description
Resume Next
End Sub
