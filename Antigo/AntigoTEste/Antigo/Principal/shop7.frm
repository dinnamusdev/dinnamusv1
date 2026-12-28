VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form shop7 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Conversão dos Dados Shop 7"
   ClientHeight    =   1170
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7530
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1170
   ScaleWidth      =   7530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3 
      Caption         =   "Apagar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   5025
      TabIndex        =   2
      Top             =   210
      Width           =   2445
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Produtos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   2580
      TabIndex        =   1
      Top             =   210
      Width           =   2445
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Clientes/Fornecedores"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   135
      TabIndex        =   0
      Top             =   210
      Width           =   2445
   End
   Begin MSAdodcLib.Adodc itenstabelapreco 
      Height          =   360
      Left            =   1080
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   360
      Left            =   1260
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Height          =   360
      Left            =   735
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      RecordSource    =   "select * from forneceproduto where codigo=null"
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
      Height          =   360
      Left            =   465
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   360
      Left            =   2715
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      RecordSource    =   "select * from produtos where dinnamus='S'"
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
   Begin MSAdodcLib.Adodc subclasses 
      Height          =   360
      Left            =   2820
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      RecordSource    =   "select * from sub_classes"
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
   Begin MSAdodcLib.Adodc classes 
      Height          =   360
      Left            =   2625
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      RecordSource    =   "select * from classes"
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
   Begin MSAdodcLib.Adodc fabricantes 
      Height          =   360
      Left            =   525
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      RecordSource    =   "select * from fabricantes"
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
      Left            =   555
      Top             =   390
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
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
   Begin MSAdodcLib.Adodc grupo 
      Height          =   360
      Left            =   465
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
   Begin MSAdodcLib.Adodc cadproduto 
      Height          =   360
      Left            =   555
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
   Begin MSAdodcLib.Adodc cli_for 
      Height          =   360
      Left            =   2640
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      RecordSource    =   "select * from cli_for"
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
   Begin MSAdodcLib.Adodc fornecedores 
      Height          =   360
      Left            =   405
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
   Begin MSAdodcLib.Adodc clientes 
      Height          =   360
      Left            =   405
      Top             =   390
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
   Begin MSAdodcLib.Adodc Shop_Apagar 
      Height          =   360
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=S7_REAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=S7_REAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from contas_pagar"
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
   Begin MSAdodcLib.Adodc Apagar 
      Height          =   360
      Left            =   4245
      Top             =   -15
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Height          =   360
      Left            =   2745
      Top             =   120
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      RecordSource    =   "select * from  baixapag"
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
Attribute VB_Name = "shop7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()




On Error GoTo asdjkasjk

Clientes.Refresh
fornecedores.Refresh
cli_for.Refresh

With cli_for.Recordset
    .MoveFirst
    While Not .EOF
    
                If !tipo = "C" Then
                   IncluirCliente
                Else
                   IncluirFornecedor
                End If
                DoEvents
                Me.Caption = !nome
                
                
               .MoveNext
    Wend


End With

MsgBox "Conversão de Clientes/Fornecedores Concluida"


Exit Sub
asdjkasjk:
MsgBox Err.Description
Resume Next


End Sub
 
 
 Private Sub IncluirCliente()
 On Error GoTo skdjskjd
 
 
 With Clientes.Recordset
             .AddNew
             !codigo = cli_for.Recordset!código
             !Loja = 1
             !tipocli = cli_for.Recordset!física_jurídica
             !nome = cli_for.Recordset!nome
             !refer1 = cli_for.Recordset!fantasia
             !endereco = cli_for.Recordset!endereço & " " & cli_for.Recordset!complemento
             !Cidade = cli_for.Recordset!Cidade
             !uf = cli_for.Recordset!estado
             !bairro = cli_for.Recordset!bairro
             !cep = cli_for.Recordset!cep
             !CPF = cli_for.Recordset!CGC
             !rg = cli_for.Recordset!inscrição
             !fone1 = cli_for.Recordset!fone_1
             !fone2 = cli_for.Recordset!fone_2
             !celular = cli_for.Recordset!fax
             !Bloqueio = cli_for.Recordset!bloqueado
             !refer2 = Left(cli_for.Recordset!comentários, 200)
             !refer3 = cli_for.Recordset!email & " " & cli_for.Recordset!home_page
             !dataad = cli_for.Recordset!data_alteração
             .Update
             
             
 End With
 
 
 
 Exit Sub
skdjskjd:
 MsgBox Err.Description
 Resume Next
 
 End Sub
 


 Private Sub IncluirFornecedor()
 On Error GoTo skdjskjd
 
 
 With fornecedores.Recordset
             .AddNew
             !codigo = cli_for.Recordset!código
             !Loja = 1
             !tipo = cli_for.Recordset!física_jurídica
             !nome = cli_for.Recordset!nome
             !refer1 = cli_for.Recordset!fantasia
             !endereco = cli_for.Recordset!endereço & " " & cli_for.Recordset!complemento
             !Cidade = cli_for.Recordset!Cidade
             !uf = cli_for.Recordset!estado
             !bairro = cli_for.Recordset!bairro
             !cep = cli_for.Recordset!cep
             !CPF = cli_for.Recordset!CGC
             !rg = cli_for.Recordset!inscrição
             !fone1 = cli_for.Recordset!fone_1
             !fone2 = cli_for.Recordset!fone_2
             !celular = cli_for.Recordset!fax
             !Bloqueio = cli_for.Recordset!bloqueado
             !refer2 = Left(cli_for.Recordset!comentários, 200)
             !refer3 = cli_for.Recordset!email & " " & cli_for.Recordset!home_page
             !dataad = cli_for.Recordset!data_alteração
             .Update
             
             
 End With
 
 
 
 Exit Sub
skdjskjd:
 MsgBox Err.Description
 Resume Next
 
 End Sub
 
Private Sub Command2_Click()


On Error GoTo asdjkasjk
cadproduto.Refresh
Produtos.Refresh
classes.Refresh
subclasses.Refresh
grupo.Refresh
itensgradeproduto.Refresh
forneceproduto.Refresh

'cria as 3 tabela de preco
tabeladepreco.Refresh
With tabeladepreco.Recordset
        .AddNew
        !codigo = 1
        !Loja = 1
        !Descricao = "PRECO1"
        .Update
        nCodigoTabela1 = !CHAVEUNICA
        
        .AddNew
        !codigo = 2
        !Loja = 1
        !Descricao = "PRECO2"
        .Update
        nCodigoTabela2 = !CHAVEUNICA
        
        .AddNew
        !codigo = 3
        !Loja = 1
        !Descricao = "PRECO3"
        .Update
        nCodigoTabela3 = !CHAVEUNICA
               
        
End With

itenstabelapreco.Refresh

With Produtos.Recordset
     .MoveFirst
     ImportaGrupo
     While Not .EOF
                 'produto
                ncodigo = !código
                cNomeProduto = !nome
                cNomeImpresso = !nome_nota
                cClasse = !classe
                cSubClasse = !sub_classe
                cUnidade = !unidade_venda
                dDataCad = !data_alteração
                nInativo = !inativo
                cFabricante = !fabricante
                nfornecedor1 = !fornecedor1
                nfornecedor2 = !fornecedor2
                nPreco1 = !preço1
                nPreco2 = !preço2
                nPreco3 = !preço3
                nCusto = !custo1
                
                cCodigoFabricante = !código_fornecedor
                With cadproduto.Recordset
                      .AddNew
                      !Loja = 1
                      !grade = 0
                      !COR = 0
                      !francionado = 0
                      !feito = 1
                      !ultimopreco = nCusto
                      !bloqueado = nInativo
                      !codigo = ncodigo
                      !nome = cNomeProduto
                      !nomeimpresso = cNomeImpresso
                      !grupo = cClasse
                      !subgrupo = cSubClasse
                      !fabricante = RetornaFabricante(cFabricante)
                      !idsubgrupo = RetornaIDSubGrupo(cClasse, cSubClasse)
                      !unidade = cUnidade
                      !DATACAD = dDataCad
                      !codaliquota = "TB"
                      !percentualdeicms = 17
                      .Update
                  End With
                  
                  'grade
                With itensgradeproduto.Recordset
                
                    .AddNew
                    !codbarraforn = cCodigoFabricante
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
                'fornecedores
                With forneceproduto.Recordset
                    If nfornecedor1 > 0 Then
                        nChaveUnicaforn = RetornaChaveUnicaFornecedor(nfornecedor1)
                        If nChaveUnicaforn > 0 Then
                           .AddNew
                           !codigoforn = nChaveUnicaforn
                           !codigo = cadproduto.Recordset!CHAVEUNICA
                           .Update
                        End If
                    End If
                    If nfornecedor2 > 0 Then
                        nChaveUnicaforn = RetornaChaveUnicaFornecedor(nfornecedor2)
                        If nChaveUnicaforn > 0 Then
                           .AddNew
                           !codigoforn = nChaveUnicaforn
                           !codigo = cadproduto.Recordset!CHAVEUNICA
                           .Update
                        End If
                    End If
                    ' preco
                    With itenstabelapreco.Recordset
                          
                          .AddNew
                          !codigo = nCodigoTabela1
                          !codigoproduto = itensgradeproduto.Recordset!CHAVEUNICA
                          !precovenda = nPreco1
                          .Update
                          
                          .AddNew
                          !codigo = nCodigoTabela2
                          !codigoproduto = itensgradeproduto.Recordset!CHAVEUNICA
                          !precovenda = nPreco2
                          .Update
                          
                          .AddNew
                          !codigo = nCodigoTabela3
                          !codigoproduto = itensgradeproduto.Recordset!CHAVEUNICA
                          !precovenda = nPreco3
                          .Update
                    
                    End With
                    
                    
                    
                End With
                
                
                Me.Caption = cNomeProduto
               .MoveNext
     Wend
        
End With



MsgBox "Conversão de Produtos Concluida"


Exit Sub
asdjkasjk:
MsgBox Err.Description
Resume Next


End Sub



Function RetornaChaveUnicaFornecedor(nFornecedor) As Integer
On Error GoTo kfjdkfj


        
fornecedores.RecordSource = "select * from fornecedores where codigo=" & nFornecedor & " and loja=1"
fornecedores.Refresh
nCodigoRetorno = 0
If fornecedores.Recordset.RecordCount > 0 Then
    nCodigoRetorno = fornecedores.Recordset!idunico
End If
RetornaChaveUnicaFornecedor = nCodigoRetorno







Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
End Function


Function RetornaFabricante(cFabricanteProduto) As Integer
On Error GoTo kfjdkfj

fabricantes.RecordSource = "select * from fabricante where nome='" & cFabricanteProduto & "' and loja=1"
fabricantes.Refresh
With fabricantes.Recordset
     If .RecordCount = 0 Then
        .AddNew
        !nome = cFabricanteProduto
        !Loja = 1
        .Update
     End If
     RetornaFabricante = !codigo
End With






Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
End Function


Function RetornaChaveUnicaGrupo(cGrupo) As Integer
On Error GoTo kfjdkfj

grupo.RecordSource = "select * from grupo where codigo=" & cGrupo & " and loja=1"
grupo.Refresh
With grupo.Recordset
     If .RecordCount > 0 Then
        RetornaChaveUnicaGrupo = !CHAVEUNICA
     Else
        RetornaChaveUnicaGrupo = 0
     End If
End With






Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
End Function


Function RetornaNomeSubGrupo(cSubGrupo) As String

On Error GoTo kfjdkfj



subclasses.RecordSource = "select * from sub_classes where código=" & cSubGrupo
subclasses.Refresh

RetornaNomeSubGrupo = subclasses.Recordset!nome

Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next

End Function

Function RetornaIDSubGrupo(cGrupo, cSubGrupo) As Integer
On Error GoTo kfjdkfj

nChaveUnicaGrupo = RetornaChaveUnicaGrupo(cGrupo)

subgrupo.RecordSource = "select * from subgrupo where codigo=" & cSubGrupo & " and codgrupo=" & nChaveUnicaGrupo
subgrupo.Refresh
With subgrupo.Recordset
     If .RecordCount = 0 Then
        .AddNew
        !codigo = cSubGrupo
        !Descricao = RetornaNomeSubGrupo(cSubGrupo)
        !CODGRUPO = nChaveUnicaGrupo
        !Loja = 1
        .Update
     End If
     RetornaIDSubGrupo = !CHAVEUNICA
End With



Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
End Function

Private Sub ImportaGrupo()
On Error GoTo skdjsdkj

With classes.Recordset
     .MoveFirst
     While Not .EOF
     
                ncodigo = !código
                cNomeGrupo = !nome
                With grupo.Recordset
                     .AddNew
                     !codigo = ncodigo
                      !Descricao = cNomeGrupo
                      !Loja = 1
                     .Update
                End With
               .MoveNext
               
     Wend
     
End With


Exit Sub
skdjsdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_Click()
On Error GoTo skdjskdjsk

Shop_Apagar.Refresh

apagar.Refresh
baixapag.Refresh


With Shop_Apagar.Recordset
     .MoveFirst
     While Not .EOF
     
     
               nFornecedor = !fornecedor
               dVenc = !data_VENCIMENTO
               dEmissao = ![data_emissão]
               dDesc = ![descrição]
               nValor = !VALOR
               nValorPago = !valor_pago
               nDataPg = IIf(IsNull(!data_pagamento), "", !data_pagamento)
               nNumNota = ![número_nota]
               
               With apagar.Recordset
                    .AddNew
                    !Loja = 1
                    !TITULO = Left(dDesc, 50)
                    !codcliente = nFornecedor
                    !nome = RetornaFornecedor(nFornecedor)
                    !VALOR = nValor
                    !emissao = dEmissao
                    !vencimento = dVenc
                    !notafiscal = nNumNota
                    If nValorPago > 0 Then
                       !valorrestante = 0
                       !dataresto = dVenc
                       !Situacao = "Q"
                       .Update
                       With baixapag.Recordset
                            .AddNew
                            !codigo = apagar.Recordset!codigo
                            !TITULO = nNumNota
                            !datapagamento = nDataPg
                            !valorpago = nValorPago
                            .Update
                       End With
                    Else
                       !Situacao = "N"
                       !valorrestante = nValor
                        !dataresto = dVenc
                        .Update
                    End If
                    Me.Caption = nNumNota
               End With
               
               .MoveNext
     Wend
MsgBox "Contas apagar Convertido!!!!", vbInformation
End With


Exit Sub
skdjskdjsk:
MsgBox Err.Description
Resume Next


End Sub
Function RetornaFornecedor(ncodigo) As String

On Error GoTo asdkaskdj

fornecedores.RecordSource = "select nome from fornecedores where loja=1 and codigo=" & ncodigo
fornecedores.Refresh
If fornecedores.Recordset.RecordCount > 0 Then
   RetornaFornecedor = Left(fornecedores.Recordset!nome, 50)
Else
   RetornaFornecedor = ""
End If



asdkaskdj:

Exit Function
Resume Next

End Function
