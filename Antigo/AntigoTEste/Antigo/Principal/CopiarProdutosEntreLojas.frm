VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form CopiarProdutos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Copiar Produtos"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6300
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   6300
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox EXPORTA 
      Caption         =   "&Gerar Arquivo para Exportação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   255
      TabIndex        =   23
      Top             =   4020
      Width           =   2235
   End
   Begin VB.Frame Frame3 
      Caption         =   "Opções da Copia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2565
      Left            =   2790
      TabIndex        =   10
      Top             =   1245
      Width           =   3405
      Begin MSDataListLib.DataCombo Produto 
         Bindings        =   "CopiarProdutosEntreLojas.frx":0000
         Height          =   315
         Left            =   900
         TabIndex        =   15
         Top             =   285
         Width           =   2400
         _ExtentX        =   4233
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo gruposele 
         Bindings        =   "CopiarProdutosEntreLojas.frx":0017
         Height          =   315
         Left            =   1050
         TabIndex        =   17
         Top             =   1455
         Width           =   2145
         _ExtentX        =   3784
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSMask.MaskEdBox datacadastroi 
         Height          =   315
         Left            =   390
         TabIndex        =   16
         Top             =   960
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo subgruposele 
         Bindings        =   "CopiarProdutosEntreLojas.frx":002C
         Height          =   315
         Left            =   1065
         TabIndex        =   18
         Top             =   2070
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSMask.MaskEdBox datacadastrof 
         Height          =   315
         Left            =   1875
         TabIndex        =   26
         Top             =   960
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin VB.Label Label8 
         Caption         =   "DE"
         Height          =   285
         Left            =   120
         TabIndex        =   28
         Top             =   990
         Width           =   285
      End
      Begin VB.Label Label7 
         Caption         =   "A"
         Height          =   285
         Left            =   1710
         TabIndex        =   27
         Top             =   1005
         Width           =   285
      End
      Begin VB.Label Label6 
         Caption         =   "Sub-Grupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   135
         TabIndex        =   22
         Top             =   2070
         Width           =   1545
      End
      Begin VB.Label Label5 
         Caption         =   "Grupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   135
         TabIndex        =   21
         Top             =   1500
         Width           =   1545
      End
      Begin VB.Label Label4 
         Caption         =   "Data de Cadastro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   90
         TabIndex        =   20
         Top             =   660
         Width           =   1545
      End
      Begin VB.Label Label3 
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
         Height          =   270
         Left            =   150
         TabIndex        =   19
         Top             =   330
         Width           =   675
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Opções da Copia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2565
      Left            =   180
      TabIndex        =   9
      Top             =   1245
      Width           =   2565
      Begin VB.OptionButton Option4 
         Caption         =   "Por Grupo/Sub-Grupo"
         Height          =   255
         Left            =   195
         TabIndex        =   14
         Top             =   1995
         Width           =   2325
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Por Produto"
         Height          =   255
         Left            =   210
         TabIndex        =   12
         Top             =   900
         Width           =   2325
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Por Data de Cadastro"
         Height          =   255
         Left            =   195
         TabIndex        =   13
         Top             =   1455
         Width           =   2325
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Total ( Todos os Produtos )"
         Height          =   255
         Left            =   195
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   2325
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Status"
      Height          =   510
      Left            =   135
      TabIndex        =   7
      Top             =   4650
      Width           =   6060
      Begin VB.Label STATUS 
         Alignment       =   2  'Center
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
         Height          =   240
         Left            =   135
         TabIndex        =   8
         Top             =   180
         Width           =   5820
      End
   End
   Begin MSComctlLib.ProgressBar barraprocesso 
      Height          =   435
      Left            =   150
      TabIndex        =   6
      Top             =   5265
      Visible         =   0   'False
      Width           =   6030
      _ExtentX        =   10636
      _ExtentY        =   767
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Iniciar &Copia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   2685
      Picture         =   "CopiarProdutosEntreLojas.frx":0044
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3885
      Width           =   1260
   End
   Begin MSDataListLib.DataCombo origem 
      Bindings        =   "CopiarProdutosEntreLojas.frx":06AE
      Height          =   315
      Left            =   1635
      TabIndex        =   2
      Top             =   195
      Width           =   4545
      _ExtentX        =   8017
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Nome"
      Text            =   ""
   End
   Begin ComCtl2.Animation anima 
      Height          =   660
      Left            =   1080
      TabIndex        =   0
      Top             =   5760
      Width           =   1005
      _ExtentX        =   1773
      _ExtentY        =   1164
      _Version        =   327681
      AutoPlay        =   -1  'True
      FullWidth       =   67
      FullHeight      =   44
   End
   Begin MSDataListLib.DataCombo destino 
      Bindings        =   "CopiarProdutosEntreLojas.frx":06C2
      Height          =   315
      Left            =   1635
      TabIndex        =   4
      Top             =   585
      Width           =   4545
      _ExtentX        =   8017
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Nome"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc lojas 
      Height          =   330
      Left            =   720
      Top             =   2385
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas order by nome"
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
   Begin MSAdodcLib.Adodc tabelas 
      Height          =   330
      Left            =   600
      Top             =   2415
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from Tabeladepreco"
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
      Left            =   450
      Top             =   2955
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc itensgrade 
      Height          =   330
      Left            =   450
      Top             =   2955
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
   Begin MSAdodcLib.Adodc grades 
      Height          =   330
      Left            =   450
      Top             =   2955
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grade where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensTabelaGrade 
      Height          =   330
      Left            =   450
      Top             =   2955
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itenstabgrade where codigo=null"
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
   Begin MSAdodcLib.Adodc cores 
      Height          =   330
      Left            =   450
      Top             =   2955
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cores where codigo=null"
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
   Begin MSAdodcLib.Adodc grupos 
      Height          =   330
      Left            =   450
      Top             =   2955
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grupo where codigo=null"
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
   Begin MSAdodcLib.Adodc subgrupos 
      Height          =   330
      Left            =   555
      Top             =   2775
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from subgrupo where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensTabelaPreco 
      Height          =   330
      Left            =   660
      Top             =   2760
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from Itenstabelapreco where codigo=null"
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
      Height          =   330
      Left            =   540
      Top             =   2715
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from fornecedores where codigo=null"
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
   Begin MSAdodcLib.Adodc ForneceProduto 
      Height          =   330
      Left            =   405
      Top             =   2685
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ForneceProduto where codigo=null"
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
   Begin MSAdodcLib.Adodc gradedestino 
      Height          =   330
      Left            =   315
      Top             =   2625
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grade where codigo=null"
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
   Begin MSAdodcLib.Adodc itensgradedestino 
      Height          =   330
      Left            =   525
      Top             =   2610
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itenstabgrade where codigo=null"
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
   Begin MSAdodcLib.Adodc grupodestino 
      Height          =   330
      Left            =   3015
      Top             =   3285
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grupo where codigo=null"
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
   Begin MSAdodcLib.Adodc subgrupodestino 
      Height          =   330
      Left            =   3375
      Top             =   2550
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from subgrupo where codigo=null"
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
   Begin MSAdodcLib.Adodc coresdestino 
      Height          =   330
      Left            =   3315
      Top             =   3270
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cores where codigo=null"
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
   Begin VB.TextBox confirmado 
      Height          =   285
      Left            =   1425
      TabIndex        =   24
      Text            =   "NÃO"
      Top             =   2355
      Visible         =   0   'False
      Width           =   630
   End
   Begin MSAdodcLib.Adodc produtos2 
      Height          =   330
      Left            =   360
      Top             =   1980
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensgradeProduto 
      Height          =   330
      Left            =   300
      Top             =   1860
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
   Begin MSAdodcLib.Adodc Itensgradeproduto2 
      Height          =   330
      Left            =   750
      Top             =   1920
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
   Begin VB.TextBox codigoproduto 
      Height          =   300
      Left            =   1935
      TabIndex        =   25
      Top             =   2085
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.TextBox codigogrupo 
      Height          =   285
      Left            =   1215
      TabIndex        =   29
      Top             =   2205
      Visible         =   0   'False
      Width           =   630
   End
   Begin VB.TextBox codigosubgrupo 
      Height          =   285
      Left            =   645
      TabIndex        =   30
      Top             =   2085
      Visible         =   0   'False
      Width           =   630
   End
   Begin VB.TextBox chaveunicagrupo 
      Height          =   285
      Left            =   1590
      TabIndex        =   31
      Top             =   2010
      Visible         =   0   'False
      Width           =   630
   End
   Begin MSAdodcLib.Adodc ForneceDestino 
      Height          =   330
      Left            =   615
      Top             =   1860
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from fornecedores where codigo=null"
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
   Begin MSAdodcLib.Adodc ForneceProduto2 
      Height          =   330
      Left            =   765
      Top             =   1845
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ForneceProduto where codigo=null"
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
   Begin VB.Label caminho 
      Caption         =   "Label9"
      Height          =   315
      Left            =   2775
      TabIndex        =   32
      Top             =   5970
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.Label Label2 
      Caption         =   "Loja de Destino"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   120
      TabIndex        =   5
      Top             =   645
      Width           =   1635
   End
   Begin VB.Label Label1 
      Caption         =   "Loja de Origem"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   3
      Top             =   255
      Width           =   1635
   End
End
Attribute VB_Name = "CopiarProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim nProdutos, nGrupo, nSubgrupo, nGrade, nTabGrade, nFornecedor, nItensGrade, nFornecProduto, nCores As Integer

Private Sub ChProdutos_Click()
If ChProdutos.Value = 1 Then
   ChGrades.Value = 1
   ChGrades.Enabled = False
   chGrupos.Value = 1
   chGrupos.Enabled = False
   ChCores.Value = 1
   ChCores.Enabled = False
   ChFornecedores.Value = 1
   ChFornecedores.Enabled = False
Else
   ChGrades.Value = 0
   ChGrades.Enabled = True
   chGrupos.Value = 0
   chGrupos.Enabled = True
   ChCores.Value = 0
   ChCores.Enabled = True
   ChFornecedores.Value = 0
   ChFornecedores.Enabled = True

End If
End Sub

Private Sub Command1_Click()
On Error GoTo dndfkjd
   Dim nCodigoLojaOrigem As Integer
   Dim nCodigoLojaDestino As Integer

   lojas.RecordSource = "select * from lojas"
   lojas.Refresh
   With lojas.Recordset
        .MoveFirst
        .Find ("nome='" & origem & "'")
        nCodigoLojaOrigem = !codigo
        
        .MoveFirst
        .Find ("nome='" & destino & "'")
        nCodigoLojaDestino = !codigo
        
   End With


If Option1.Value = True Then
   ProdutosACopiar.Produtos.RecordSource = "select codigo,nome,datacad  from cadproduto where loja=" & nCodigoLojaOrigem & " order by codigo"
   ProdutosACopiar.Produtos.Refresh
End If
If Option3.Value = True Then
   ProdutosACopiar.Produtos.RecordSource = "select codigo,nome,datacad  from cadproduto where codigo=" & Val(codigoproduto) & " and loja=" & nCodigoLojaOrigem & " order by codigo"
   ProdutosACopiar.Produtos.Refresh
End If

If Option2.Value = True Then
   ProdutosACopiar.Produtos.RecordSource = "select codigo,nome,datacad  from cadproduto where datacad>='" & datacadastroi & "' and datacad <='" & datacadastrof & "' and loja=" & nCodigoLojaOrigem & " order by codigo"
   ProdutosACopiar.Produtos.Refresh
End If

If Option4.Value = True Then
   If subgruposele = "TODOS" Then
      ProdutosACopiar.Produtos.RecordSource = "select codigo,nome,datacad  from cadproduto where GRUPO='" & codigogrupo & "' and loja=" & nCodigoLojaOrigem & " order by codigo"
      ProdutosACopiar.Produtos.Refresh
   Else
      ProdutosACopiar.Produtos.RecordSource = "select codigo,nome,datacad  from cadproduto where GRUPO='" & codigogrupo & "' AND SUBGRUPO='" & codigosubgrupo & "' and loja=" & nCodigoLojaOrigem & " order by codigo"
      ProdutosACopiar.Produtos.Refresh
   End If
End If

   If ProdutosACopiar.Produtos.Recordset.RecordCount = 0 Then
       MsgBox "Não existem produtos a serem copiados", vbInformation, "Iniciar Copia"
       Exit Sub
   Else
       ProdutosACopiar.Show 1
   End If
    If confirmado = "NÃO" Then
        Exit Sub
    Else
       confirmado = "NÃO"
    End If
If MsgBox("Confirma a COPIA entre as Lojas " & Chr(13) & Chr(10) & origem & "--> " & destino & " ?", vbYesNo + vbDefaultButton2, "Iniciar Copia") = vbYes Then

 barraprocesso.Visible = True
  anima.Visible = True
  anima.Open ("filecopy.avi")
  anima.AutoPlay = True
  anima.Play
  
  If EXPORTA.Value = 1 Then
  
     If UCase(Dir(Trim(Caminho) & "\produto.din")) = "PRODUTO.DIN" Then
        Kill (Trim(Caminho) & "\produto.din")
     End If
     
     nProduto = FreeFile
     Open Trim(Caminho) & "\Produto.Din" For Append Access Write As #nProduto
     
     If UCase(Dir(Trim(Caminho) & "\ItensGrade.Din")) = "ITENSGRADE.DIN" Then
        Kill (Trim(Caminho) & "\ItensGrade.Din")
     End If
     
     nItensGrade = FreeFile
     Open Trim(Caminho) & "\ItensGrade.Din" For Append Access Write As #nItensGrade
     
     If UCase(Dir(Trim(Caminho) & "\GRUPO.DIN")) = "GRUPO.DIN" Then
        Kill (Trim(Caminho) & "\GRUPO.DIN")
     End If
     
     nGrupo = FreeFile
     Open Trim(Caminho) & "\Grupo.Din" For Append Access Write As #nGrupo
     
     If UCase(Dir(Trim(Caminho) & "\SUBGRUPO.DIN")) = "SUBGRUPO.DIN" Then
        Kill (Trim(Caminho) & "\SUBGRUPO.DIN")
     End If
     
     nSubgrupo = FreeFile
     Open Trim(Caminho) & "\Subgrupo.Din" For Append Access Write As #nSubgrupo
     
     If UCase(Dir(Trim(Caminho) & "\GRADE.DIN")) = "GRADE.DIN" Then
        Kill (Trim(Caminho) & "\GRADE.DIN")
     End If
     
     nGrade = FreeFile
     Open Trim(Caminho) & "\Grade.Din" For Append Access Write As #nGrade
     
     
     If UCase(Dir(Trim(Caminho) & "\TABGRADE.DIN")) = "TABGRADE.DIN" Then
        Kill (Trim(Caminho) & "\TABGRADE.DIN")
     End If
     nTabGrade = FreeFile
     Open Trim(Caminho) & "\TabGrade.Din" For Append Access Write As #nTabGrade
     
     
     If UCase(Dir(Trim(Caminho) & "\FORNECEDOR.DIN")) = "FORNECEDOR.DIN" Then
        Kill (Trim(Caminho) & "\FORNECEDOR.DIN")
     End If
     nFornecedor = FreeFile
     Open Trim(Caminho) & "\Fornecedor.Din" For Append Access Write As #nFornecedor
     
     
     If UCase(Dir(Trim(Caminho) & "\FORNECPRODUTO.DIN")) = "FORNECPRODUTO.DIN" Then
        Kill (Trim(Caminho) & "\FORNECPRODUTO.DIN")
     End If
     
     nFornecProduto = FreeFile
     
     Open Trim(Caminho) & "\FornecProduto.Din" For Append Access Write As #nFornecProduto
     
     
     If UCase(Dir(Trim(Caminho) & "\CORES.DIN")) = "CORES.DIN" Then
        Kill (Trim(Caminho) & "\CORES.DIN")
     End If
     
     nCores = FreeFile
     
     Open Trim(Caminho) & "\CORES.Din" For Append Access Write As #nCores
     
  End If

   nTotalRegProcesso = 0
   
   nTotalRegSincronismo = 0
   status = "COPIANDO PRODUTOS"
   status.Refresh
      
      If Option1.Value = True Then
         Produtos.RecordSource = "SELECT * FROM CADPRODUTO WHERE LOJA=" & nCodigoLojaOrigem
         Produtos.Refresh
         'nMenorCodigo = produtos.Recordset!menorcodigo
         'produtos.RecordSource = "SELECT max(CHAVEUNICA) as MaiorCodigo FROM CADPRODUTO WHERE LOJA=" & nCodigoLojaOrigem
         'produtos.Refresh
         'nMaiorCodigo = produtos.Recordset!maiorCodigo
         
      End If
      If Option3.Value = True Then
         
         Produtos.RecordSource = "SELECT * from cadproduto where codigo=" & Val(codigoproduto) & " and loja=" & nCodigoLojaOrigem
         Produtos.Refresh
         'nMenorCodigo = produtos.Recordset!menorcodigo
         'produtos.RecordSource = "SELECT Max(CHAVEUNICA) as MaiorCodigo from cadproduto where codigo=" & Val(codigoproduto) & " and loja=" & nCodigoLojaOrigem
         'produtos.Refresh
         'nMaiorCodigo = produtos.Recordset!maiorCodigo
      End If
      
      If Option2.Value = True Then
         Produtos.RecordSource = "SELECT * from  cadproduto where datacad>='" & datacadastroi & "' and datacad <='" & datacadastrof & "' and loja=" & nCodigoLojaOrigem
         Produtos.Refresh
         'nMenorCodigo = produtos.Recordset!menorcodigo
        '
        ' produtos.RecordSource = "SELECT Max(CHAVEUNICA) as MaiorCodigo  from cadproduto where datacad>='" & datacadastroi & "' and datacad <='" & datacadastrof & "' and loja=" & nCodigoLojaOrigem
         'produtos.Refresh
         'nMaiorCodigo = produtos.Recordset!maiorCodigo
      End If
      
      If Option4.Value = True Then
         If subgruposele = "TODOS" Then
            Produtos.RecordSource = "SELECT * from cadproduto where GRUPO='" & codigogrupo & "' and loja=" & nCodigoLojaOrigem
            Produtos.Refresh
           'nMenorCodigo = produtos.Recordset!menorcodigo
           ' produtos.RecordSource = "SELECT Max(CHAVEUNICA) as MaiorCodigo from cadproduto where GRUPO='" & codigogrupo & "' and loja=" & nCodigoLojaOrigem
           ' produtos.Refresh
           ' nMaiorCodigo = produtos.Recordset!maiorCodigo
         Else
            Produtos.RecordSource = "SELECT * from cadproduto where GRUPO='" & codigogrupo & "' AND SUBGRUPO='" & codigosubgrupo & "' and loja=" & nCodigoLojaOrigem
            Produtos.Refresh
            'nMenorCodigo = produtos.Recordset!menorcodigo
            'produtos.RecordSource = "SELECT Max(CHAVEUNICA) as MaiorCodigo from cadproduto where GRUPO='" & codigogrupo & "' AND SUBGRUPO='" & codigosubgrupo & "' and loja=" & nCodigoLojaOrigem
            'produtos.Refresh
            'nMaiorCodigo = produtos.Recordset!maiorCodigo
         End If
      End If
       
         nTotalRegProcesso = Produtos.Recordset.RecordCount
         
         barraprocesso.Min = 1
         
         
         
         barraprocesso.Max = nTotalRegProcesso + 1
         
         barraprocesso.Value = 1
         Itensgradeproduto2.Refresh
         ForneceProduto2.Refresh
         Produtos.Recordset.MoveFirst
         While Not Produtos.Recordset.EOF
            c = Produtos.Recordset.AbsolutePosition
            
             CopiarProdutos.Caption = "Copiar Produtos - Lendo Registro " & barraprocesso.Value & "/" & nTotalRegProcesso
             barraprocesso.Value = Produtos.Recordset.AbsolutePosition + 1
             'produtos.RecordSource = "select CHAVEUNICA,codigo,loja,nome,minimo,comissaoadicional,margemdelucro,datacad,codgrade,unidade,grupo,subgrupo,IDSUBGRUPO,ultimopreco,[tributaçãoicms],codaliquota,dataultpreco FROM CADPRODUTO where chaveunica=" & nCodigoProdutoAtual
             'produtos.Refresh
             With Produtos.Recordset
                 'If .RecordCount > 0 Then
                     xCodProduto = !codigo
                     produtos2.RecordSource = "select * from cadproduto where codigo=" & xCodProduto & " and loja=" & nCodigoLojaDestino
                     produtos2.Refresh
                     If produtos2.Recordset.RecordCount = 0 Then
                     DoEvents
                     xcodigo = !codigo
                     xnome = !nome
                     xminino = !minimo
                     xcomissaoadicional = !comissaoadicional
                     xmargemdelucro = !margemdelucro
                     xdatacad = !DATACAD
                     xcodgrade = !CODGRADE

                     If Not IsNull(!CODGRADE) Then
                        nRet = IncluiGrade(!CODGRADE, nCodigoLojaOrigem, nCodigoLojaDestino)
                     End If
                     xunidade = !unidade
                     xgrupo = !grupo
                     xsubgrupo = !subgrupo
                     
                     
                     
                     nRetSubGrupo = IncluiGrupo(IIf(IsNull(!grupo), 0, !grupo), IIf(IsNull(!subgrupo), 0, !subgrupo), nCodigoLojaOrigem, nCodigoLojaDestino)
                     xidsubgrupo = nRetSubGrupo
                     xultimopreco = !ultimopreco
                     xtributacao = ![tributaçãoicms]
                     xcodaliquota = !codaliquota
                     xCor = !COR
                     xgrade = !grade
                     xdetautpreco = !dataultpreco
                     With produtos2.Recordset
                     
                        .AddNew
                        !codigo = xcodigo
                        !Loja = nCodigoLojaDestino
                        !nome = xnome
                        !minimo = xminino
                        !comissaoadicional = xcomissaoadicional
                        !margemdelucro = xmargemdelucro
                        !DATACAD = xdatacad
                        !CODGRADE = xcodgrade
                        !grade = xgrade
                        !COR = xCor
                        !unidade = xunidade
                        !grupo = xgrupo
                        !subgrupo = xsubgrupo
                        !idsubgrupo = xidsubgrupo
                        !ultimopreco = xultimopreco
                        ![tributaçãoicms] = xtributacao
                        !codaliquota = xcodaliquota
                        !dataultpreco = xdetautpreco
                        
                        !feito = 1
                        .Update
                  
                     End With
                     If EXPORTA.Value = 1 Then
                     
                         Write #nProduto, produtos2.Recordset!CHAVEUNICA & " ; " & xcodigo & " ; " & nCodigoLojaDestino & " ; " & xnome & " ; " & xminimo & " ; " & xcomissaoadicional & " ; " & xmargemdelucro & " ; " & xdatacad & " ; " & xgrade & " ; " & xCor & " ; " & xunidade & " ; " & xgrupo & " ; " & xsubgrupo & " ; " & xultimopreco & " ; " & xtributacao & " ; " & xAliquota & " ; " & xdetautpreco

                     
                     End If
                     ' copiando grade
                     
                     itensgradeproduto.RecordSource = "select * from itensgradeproduto where codigo=" & Produtos.Recordset!CHAVEUNICA
                     itensgradeproduto.Refresh
                     
                     With Itensgradeproduto2.Recordset
                          If itensgradeproduto.Recordset.RecordCount > 0 Then
                              itensgradeproduto.Recordset.MoveFirst
                              
                              While Not itensgradeproduto.Recordset.EOF
                                        .AddNew
                                        !codigo = produtos2.Recordset!CHAVEUNICA
                                        !codicorprod = itensgradeproduto.Recordset!codicorprod
                                        If Not IsNull(!codicorprod) Then
                                        nRet = IncluiCores(!codicorprod, nCodigoLojaOrigem, nCodigoLojaDestino)
                                        End If
                                        !COR = itensgradeproduto.Recordset!COR
                                        !tamanho = itensgradeproduto.Recordset!tamanho
                                        !Loja = nCodigoLojaDestino
                                        !precocompra = itensgradeproduto.Recordset!precocompra
                                        !precovenda = itensgradeproduto.Recordset!precovenda
                                        !estoqueinicial = 0
                                        !codbarraint = itensgradeproduto.Recordset!codbarraint
                                        !codbarraforn = itensgradeproduto.Recordset!codbarraforn
                                        !Referencia = itensgradeproduto.Recordset!Referencia
                                        !jafeito = "S"
                                        !chavelojaorigem = itensgradeproduto.Recordset!CHAVEUNICA
                                        .Update
                                        If EXPORTA.Value = 1 Then
                                           Write #nItensGrade, produtos2.Recordset!CHAVEUNICA & " ; " & !codicorprod & " ; " & !COR & " ; " & !tamanho & " ; " & !precovenda & " ; " & !precocompra & " ; " & !codbarraint & " ; " & !codbarraforn & " ; " & !Referencia
                                        End If
                                        
                                        
                                        itensgradeproduto.Recordset.MoveNext
                              Wend
                          End If
                          
                   End With
                                      
                   
                     forneceproduto.RecordSource = "select * from forneceproduto where codigo=" & Produtos.Recordset!CHAVEUNICA
                     forneceproduto.Refresh
                     With ForneceProduto2.Recordset
                          If forneceproduto.Recordset.RecordCount > 0 Then
                              forneceproduto.Recordset.MoveFirst
                              While Not forneceproduto.Recordset.EOF
                                        
                                        .AddNew
                                        !codigo = produtos2.Recordset!CHAVEUNICA
                                        If Not IsNull(forneceproduto.Recordset!codigoforn) Then
                                           nretChaveFornecedor = IncluiFornecedores(forneceproduto.Recordset!codigoforn, nCodigoLojaOrigem, nCodigoLojaDestino)
                                           !codigoforn = nretChaveFornecedor
                                           !precocompra = forneceproduto.Recordset!precocompra
                                        End If
                                        .Update
                                        
                                        
                                        If EXPORTA.Value = 1 Then
                                           Write #nFornecProduto, !codigo & " ; " & !codigoforn & " ; " & !precocompra
                                        End If
                                        forneceproduto.Recordset.MoveNext
                              Wend
                          End If
                   End With
                   
                   
                   
                 End If
               'End If
                 
             End With
             
       '      produtos.Recordset.MoveLast
             Produtos.Recordset.MoveNext
             
         Wend

         
         Close (nProdutos): Close (nGrupo):  Close (nSubgrupo): Close (nGrade)
         Close (nTabGrade): Close (nFornecedor): Close (nItensGrade)
         Close (nFornecProduto):   Close (nCores)
         
         
   barraprocesso.Visible = False
   
    anima.AutoPlay = False
    anima.Visible = False
    status = "COPIA CONCLUIDA !!!"
End If







Exit Sub
dndfkjd:
MsgBox Err.Description
 Resume Next
End Sub




Function IncluiFornecedores(nCodigoFornecedor As Integer, nLojaOrigem As Integer, nLojaDestino As Integer) As Variant
On Error GoTo DFKJFDKJ
       status = "COPIANDO FORNECEDORES"
       status.Refresh
      
      fornecedores.RecordSource = "select * from FORNECEDORES where loja=" & nLojaOrigem & " and  IDUNICO=" & nCodigoFornecedor
      fornecedores.Refresh
      With fornecedores.Recordset
           If .RecordCount > 0 Then
              nTotalRegProcesso = .RecordCount
              .MoveFirst
              While Not .EOF
                        ForneceDestino.RecordSource = "select * from fornecedores where codigo=" & !codigo & " and  loja=" & nLojaDestino
                        ForneceDestino.Refresh
                        If ForneceDestino.Recordset.RecordCount = 0 Then
                          If EXPORTA.Value = 1 Then
                              Write #nFornecedor, !codigo & " ; " & !nome & " ; " & endereco & " ; " & nLojaDestino & " ; " & !bairro & " ; " & !Cidade & " ; " & !uf & " ; " & !cep & " ; " & !fone1 & " ; " & !fone2 & " ; " & !celular & " ; " & !CPF & " ; " & !rg & " ; " & !refer1 & " ; " & !foner1 & " ; " & !refer2 & " ; " & !foner2 & " ; " & !refer3 & " ; " & !foner3
                           End If
                           ForneceDestino.Recordset.AddNew
                           ForneceDestino.Recordset!codigo = !codigo
                           ForneceDestino.Recordset!codigolojaorigem = !idunico
                           
                           ForneceDestino.Recordset!nome = !nome
                           ForneceDestino.Recordset!endereco = !endereco
                           ForneceDestino.Recordset!Loja = nLojaDestino
                           ForneceDestino.Recordset!bairro = !bairro
                           ForneceDestino.Recordset!Cidade = !Cidade
                           ForneceDestino.Recordset!uf = !uf
                           ForneceDestino.Recordset!cep = !cep
                           ForneceDestino.Recordset!fone1 = !fone1
                           ForneceDestino.Recordset!fone2 = !fone2
                           ForneceDestino.Recordset!celular = !celular
                           ForneceDestino.Recordset!Bloqueio = !Bloqueio
                           ForneceDestino.Recordset!motivo = !motivo
                           ForneceDestino.Recordset!CPF = !CPF
                           ForneceDestino.Recordset!rg = (!rg)
                           ForneceDestino.Recordset!refer1 = (!refer1)
                           ForneceDestino.Recordset!foner1 = (!foner1)
                           
                           ForneceDestino.Recordset!refer2 = (!refer2)
                           ForneceDestino.Recordset!foner2 = (!foner2)
                           
                           ForneceDestino.Recordset!refer3 = (!refer3)
                           ForneceDestino.Recordset!foner3 = (!foner3)
                           
                           ForneceDestino.Recordset!dataad = (!dataad)
                           ForneceDestino.Recordset.Update
                        End If
                        IncluiFornecedores = ForneceDestino.Recordset!idunico
                        
                        
                        .MoveNext
              Wend
           End If
      End With
      Exit Function
DFKJFDKJ:
      MsgBox Err.Description
      Resume Next

End Function
      



Function IncluiCores(nCodigoCor As Integer, nLojaOrigem As Integer, nLojaDestino As Integer) As Integer

On Error GoTo dfkjdfkj

       status = "COPIANDO CORES"
       status.Refresh
      ' Copiar Tabela de Grades
      
            
      

      
      
      Cores.RecordSource = "select * from CORES where loja=" & nLojaOrigem & " and codigo=" & nCodigoCor
      Cores.Refresh
      
      
      With Cores.Recordset
           If .RecordCount > 0 Then
              .MoveFirst
              While Not .EOF
                        coresdestino.RecordSource = "select * from cores where codigo=" & !codigo & " and  loja=" & nLojaDestino
                        coresdestino.Refresh
                        If coresdestino.Recordset.RecordCount = 0 Then
                           coresdestino.Recordset.AddNew
                           coresdestino.Recordset!codigo = !codigo
                           coresdestino.Recordset!Loja = nLojaDestino
                           coresdestino.Recordset!Descricao = !Descricao
                           coresdestino.Recordset.Update
                           If EXPORTA.Value = 1 Then
                              Write #nCores, !codigo & " ; " & nLojaDestino & " ; " & !Descricao
                           End If
                        End If
                        
                        .MoveNext
              Wend
           End If
      End With
      IncluiCores = 0
      Exit Function
dfkjdfkj:
      MsgBox Err.Description
      Resume Next
      
End Function



Function IncluiGrupo(nCodigoGrupo As Integer, nCodigoSubGrupo As Integer, nLojaOrigem As Integer, nLojaDestino As Integer) As Variant


On Error GoTo SADJASDH
status = "COPIANDO GRUPOS E SUB-GRUPOS"
       status.Refresh
      ' Copiar Tabela de Grades
      grupos.Refresh
      subgrupos.Refresh
      
      
      
      grupos.RecordSource = "select * from grupo where loja=" & nLojaOrigem & " and codigo=" & nCodigoGrupo
      grupos.Refresh
      If grupos.Recordset.RecordCount > 0 Then
        nCodigoGrupoOrigem = grupos.Recordset!CHAVEUNICA
      End If
      
      
      
      subgrupodestino.RecordSource = "Select * from grupo where codigo=null"
      grupodestino.Refresh
      subgrupodestino.RecordSource = "Select * from subgrupo where codigo=null"
      subgrupodestino.Refresh
      
      With grupos.Recordset
           If .RecordCount > 0 Then
              .MoveFirst
              While Not .EOF
                        grupodestino.RecordSource = "select * from grupo where codigo=" & !codigo & " and loja=" & nLojaDestino
                        grupodestino.Refresh
                        If grupodestino.Recordset.RecordCount = 0 Then
                           grupodestino.Recordset.AddNew
                           grupodestino.Recordset!codigo = !codigo
                           grupodestino.Recordset!Loja = nLojaDestino
                           grupodestino.Recordset!Descricao = !Descricao
                           grupodestino.Recordset.Update
                           If EXPORTA.Value = 1 Then
                              Write #nGrupo, !codigo & " ; " & nLojaDestino & " ; " & !Descricao & " ; " & grupodestino.Recordset!CHAVEUNICA
                           End If
                        End If
                        
                        
                        
                        nCodigoGrupoDestino = grupodestino.Recordset!CHAVEUNICA
                        subgrupos.RecordSource = "select *  from subgrupo where codgrupo = " & nCodigoGrupoDestino & " and codigo=" & nCodigoSubGrupo
                        subgrupos.Refresh
                        With subgrupos.Recordset
                             If .RecordCount = 0 Then
                                nCodigoGrupoOrigem = grupos.Recordset!CHAVEUNICA
                                subgrupos.RecordSource = "select *  from subgrupo where codgrupo = " & nCodigoGrupoOrigem & " and codigo=" & nCodigoSubGrupo
                                subgrupos.Refresh
                                subgrupodestino.Recordset.AddNew
                                subgrupodestino.Recordset!CODGRUPO = nCodigoGrupoDestino
                                subgrupodestino.Recordset!codigo = nCodigoSubGrupo
                                If subgrupos.Recordset.AbsolutePosition > 0 Then
                                   subgrupodestino.Recordset!Descricao = subgrupos.Recordset!Descricao
                                End If
                                subgrupodestino.Recordset!Loja = nLojaDestino
                                subgrupodestino.Recordset.Update
                                If EXPORTA.Value = 1 Then
                                  Write #nSubgrupo, nCodigoGrupoDestino & " ; " & nCodigoSubGrupo & " ; " & subgrupodestino.Recordset!Descricao & " ; " & subgrupodestino.Recordset!CHAVEUNICA
                                End If

                                IncluiGrupo = subgrupodestino.Recordset!CHAVEUNICA
                      
                             Else
                                 subgrupodestino.RecordSource = "select chaveunica from subgrupo where codgrupo=" & nCodigoGrupoDestino & " and loja=" & nLojaDestino
                                 subgrupodestino.Refresh
                                 If subgrupodestino.Recordset.RecordCount > 0 Then
                                    IncluiGrupo = subgrupodestino.Recordset!CHAVEUNICA
                                 End If
                                 
                             End If
                        End With
                        
                        
                        
                        .MoveNext
                        
              Wend
           End If
      End With
        Exit Function
SADJASDH:
        MsgBox Err.Description
        Resume Next
End Function




Function IncluiGrade(nCodigoGrade As Integer, nLojaOrigem As Variant, nLojaDestino As Variant) As Integer


status = "COPIANDO TABELA DE GRADE"
      status.Refresh
      ' Copiar Tabela de Grades
      Grades.Refresh
      ItensTabelaGrade.Refresh
      gradedestino.Refresh
      itensgradedestino.Refresh
      
      
      
      Grades.RecordSource = "select * from grade where loja=" & nLojaOrigem & " and codigo=" & nCodigoGrade
      Grades.Refresh
      
      
      With Grades.Recordset
           If .RecordCount > 0 Then
              Grades.Recordset.MoveFirst
              While Not Grades.Recordset.EOF
                        gradedestino.RecordSource = "select * from grade where codigo=" & Grades.Recordset!codigo & " and loja=" & nLojaDestino
                        gradedestino.Refresh
                        If gradedestino.Recordset.RecordCount = 0 Then
                        
                        
                        gradedestino.Recordset.AddNew
                        gradedestino.Recordset!codigo = Grades.Recordset!codigo
                        gradedestino.Recordset!Loja = nLojaDestino
                        gradedestino.Recordset!Descricao = Grades.Recordset!Descricao
                        gradedestino.Recordset.Update
                        nCodigoGradeDestino = gradedestino.Recordset!CHAVEUNICA
                        
                        If EXPORTA.Value = 1 Then
                           Write #nGrade, Grades.Recordset!codigo & " ; " & nLojaDestino & " ; " & Grades.Recordset!Descricao & " ; " & nCodigoGradeDestino
                        End If
                        
                        ItensTabelaGrade.RecordSource = "select *  from itenstabgrade where codigo = " & !CHAVEUNICA
                        ItensTabelaGrade.Refresh
                        With ItensTabelaGrade.Recordset
                             If .RecordCount > 0 Then
                                .MoveFirst
                                While Not .EOF
                                           itensgradedestino.Recordset.AddNew
                                           itensgradedestino.Recordset!codigo = nCodigoGradeDestino
                                           itensgradedestino.Recordset!sequencia = !sequencia
                                           itensgradedestino.Recordset!tamanho = !tamanho
                                           itensgradedestino.Recordset.Update
                                           If EXPORTA.Value = 1 Then
                                              Write #nTabGrade, nCodigoGradeDestino & " ; " & !sequencia & " ; " & !tamanho
                                           End If
                                           
                                           .MoveNext
                                Wend
                             End If
                        End With
                        End If
                        
                        
                        Grades.Recordset.MoveNext
                        
              Wend
           End If
      End With
   IncluiGrade = 0
End Function

Private Sub Command2_Click()

End Sub

Private Sub datacadastro_GotFocus()
datacadastro.Mask = "99/99/99"
datacadastro.Format = "dd/mm/yyyy"
datacadastro.SelStart = 0
datacadastro.SelLength = Len(datacadastro)
End Sub

Private Sub datacadastro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command1.SetFocus
End If
End Sub

Private Sub datacadastrof_GotFocus()
If Not IsDate(datacadastrof) Then
   datacadastrof = datacadastroi
End If
datacadastrof.Mask = "99/99/99"
datacadastrof.Format = "dd/mm/yyyy"
datacadastrof.SelStart = 0
datacadastrof.SelLength = Len(datacadastrof)

    
End Sub

Private Sub datacadastrof_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command1.SetFocus
End If
End Sub

Private Sub datacadastroi_GotFocus()
datacadastroi.Mask = "99/99/99"
datacadastroi.Format = "dd/mm/yyyy"
datacadastroi.SelStart = 0
datacadastroi.SelLength = Len(datacadastroi)
End Sub

Private Sub datacadastroi_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    datacadastrof.SetFocus
End If
End Sub

Private Sub destino_GotFocus()
On Error GoTo skjdskjs

If Len(Trim(origem)) > 0 Then
   lojas.RecordSource = "select * from lojas where nome<>'" & origem & "'"
   lojas.Refresh
   destino.ReFill
End If


Exit Sub
skjdskjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub destino_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Option1.SetFocus
End If
End Sub

Private Sub EXPORTA_Click()
If EXPORTA.Value = 1 Then
   LocalArquivo.Show 1
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
   Unload Me
End If
If KeyCode = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub MaskEdBox1_Change()

End Sub

Private Sub MaskEdBox1_GotFocus()

End Sub

Private Sub gruposele_GotFocus()
On Error GoTo dfsdfsdj

   lojas.RecordSource = "select * from lojas"
   lojas.Refresh
   With lojas.Recordset
        .MoveFirst
        .Find ("nome='" & origem & "'")
        nCodigoLojaOrigem = !codigo
   End With
   grupos.RecordSource = "select * from grupo where loja=" & nCodigoLojaOrigem
   grupos.Refresh
   If grupos.Recordset.RecordCount > 0 Then
      
      SendKeys "%{down}"
   End If

Exit Sub
dfsdfsdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gruposele_KeyPress(KeyAscii As Integer)
On Error GoTo sajhsadjhsa

If KeyAscii = 13 Then
   With grupos.Recordset
        .MoveFirst
        .Find ("descricao='" & gruposele & "'")
        If .EOF Then
            MsgBox "Grupo não localizado !!!!", vbInformation, "Consulta de Grupo"
            gruposele = ""
            Exit Sub
        End If
        codigogrupo = !codigo
        chaveunicagrupo = !CHAVEUNICA
        subgruposele.SetFocus
   End With
End If


Exit Sub
sajhsadjhsa:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Option1.Value = True Then
    produto.Enabled = False
    datacadastroi.Enabled = False
    gruposele.Enabled = False
    subgruposele.Enabled = False
End If

End If
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Option2.Value = True Then
    produto.Enabled = False
    datacadastroi.Enabled = True
    datacadastrof.Enabled = True
    gruposele.Enabled = False
    subgruposele.Enabled = False
    KeyAscii = 13
    datacadastroi.SetFocus
End If

End If
End Sub

Private Sub OPTION3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Option3.Value = True Then
    produto.Enabled = True
    datacadastroi.Enabled = False
    gruposele.Enabled = False
    subgruposele.Enabled = False
    KeyAscii = 0
    produto.SetFocus
    
End If
End If
End Sub

Private Sub OPTION4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Option4.Value = True Then
    produto.Enabled = False
    datacadastroi.Enabled = False
    datacadastrof.Enabled = False
    gruposele.Enabled = True
    subgruposele.Enabled = True
    gruposele.SetFocus
End If
End If
End Sub

Private Sub origem_GotFocus()
On Error GoTo skjdskjs

If Len(Trim(destino)) > 0 Then
   lojas.RecordSource = "select * from lojas where nome<>'" & destino & "'"
   lojas.Refresh
   origem.ReFill
End If


Exit Sub
skjdskjs:
MsgBox Err.Description
Resume Next

End Sub


Private Sub origem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    destino.SetFocus
End If
End Sub

Private Sub produto_GotFocus()
SendKeys "%{down}"
End Sub

Private Sub produto_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkfdkj
If KeyCode = 13 And Len(Trim(produto)) > 0 Then



If UCase(produto) Like Repli("#", Len(Trim(produto))) Then
   lojas.RecordSource = "select * from lojas"
   lojas.Refresh
   With lojas.Recordset
        .MoveFirst
        .Find ("nome='" & origem & "'")
        nCodigoLojaOrigem = !codigo
   End With
   
   
   Produtos.RecordSource = "select codigo,nome from cadproduto where codigo=" & Val(produto) & " and loja=" & nCodigoLojaOrigem
   Produtos.Refresh
   If Produtos.Recordset.RecordCount > 0 Then
      codigoproduto = Produtos.Recordset!codigo
      produto = Produtos.Recordset!nome
      Command1.SetFocus
   End If
Else
   lojas.RecordSource = "select * from lojas"
   lojas.Refresh
   With lojas.Recordset
        .MoveFirst
        .Find ("nome='" & origem & "'")
        If .EOF Then
            Exit Sub
        End If
        nCodigoLojaOrigem = !codigo
   End With
      
   
   Produtos.RecordSource = "select codigo,nome from cadproduto where nome ='" & produto & "' and loja=" & nCodigoLojaOrigem
   Produtos.Refresh
   If Produtos.Recordset.RecordCount = 0 Then
       MsgBox "Produto não localizado !!!", vbInformation, "Procurar Produto"
       produto = ""
       Exit Sub
   Else
       codigoproduto = Produtos.Recordset!codigo
       produto = Produtos.Recordset!nome
       Command1.SetFocus
   End If

End If
End If
If KeyCode >= 32 And Not UCase(produto) Like Repli("#", Len(Trim(produto))) Then
   If KeyCode = vbKeyDown Then
       Exit Sub
   End If
   

   
   lojas.RecordSource = "select * from lojas"
   lojas.Refresh
   With lojas.Recordset
        .MoveFirst
        .Find ("nome='" & origem & "'")
        If .EOF Then
            Exit Sub
        End If
        nCodigoLojaOrigem = !codigo
   End With
   
   
   
   Produtos.RecordSource = "select codigo,nome from cadproduto where nome like '" & produto & "%' and loja=" & nCodigoLojaOrigem
   Produtos.Refresh
   produto.Refresh

End If



Exit Sub
dkfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub subgruposele_GotFocus()
On Error GoTo sdkdfkjdf
If Len(Trim(chaveunicagrupo)) > 0 Then
   subgrupos.RecordSource = "select * from subgrupo where codGRUPO=" & Val(chaveunicagrupo)
   subgrupos.Refresh
End If



Exit Sub
sdkdfkjdf:
MsgBox Err.Description
Resume Next

End Sub

Private Sub subgruposele_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdfkjfd


If KeyAscii = 13 Then
   If Len(Trim(subgruposele)) > 0 Then
       With subgrupos.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               .Find ("descricao='" & subgruposele & "'")
               If .EOF Then
                  MsgBox "Sub-Grupo não cadastrado ", vbInformation, "Consulta de sub-grupo"
                  subgruposele = ""
                  Exit Sub
               Else
                  codigosubgrupo = !codigo
                  Command1.SetFocus
                  
               End If
            End If
       End With
   Else
       subgruposele = "TODOS"
       codigosubgrupo = ""
       Command1.SetFocus
   End If
        
End If


Exit Sub
dkjdfkjfd:
MsgBox Err.Description
Resume Next
End Sub
