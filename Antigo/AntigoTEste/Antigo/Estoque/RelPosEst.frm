VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelPosEst 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Movimentação de Posição do Estoque"
   ClientHeight    =   4635
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8025
   Icon            =   "RelPosEst.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4635
   ScaleWidth      =   8025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Height          =   660
      Left            =   120
      TabIndex        =   30
      Top             =   2160
      Width           =   5775
      Begin VB.TextBox txCodFabric 
         Height          =   315
         Left            =   1080
         TabIndex        =   9
         Top             =   240
         Width           =   495
      End
      Begin MSDataListLib.DataCombo dcNomeFabric 
         Bindings        =   "RelPosEst.frx":1CFA
         Height          =   315
         Left            =   1560
         TabIndex        =   10
         Top             =   240
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fabricante:"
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
         Index           =   0
         Left            =   45
         TabIndex        =   31
         Top             =   285
         Width           =   975
      End
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Relatório Resumido"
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
      Height          =   225
      Left            =   1180
      TabIndex        =   3
      Top             =   600
      Visible         =   0   'False
      Width           =   3465
   End
   Begin VB.Frame fraData 
      BackColor       =   &H00DDECEE&
      Caption         =   "Período"
      Height          =   1035
      Left            =   4680
      TabIndex        =   24
      Top             =   0
      Width           =   3255
      Begin MSMask.MaskEdBox datai 
         Height          =   300
         Left            =   510
         TabIndex        =   1
         Top             =   240
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   300
         Left            =   2055
         TabIndex        =   2
         Top             =   240
         Width           =   1080
         _ExtentX        =   1905
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dcLojas 
         Bindings        =   "RelPosEst.frx":1D14
         Height          =   315
         Left            =   510
         TabIndex        =   33
         Top             =   585
         Visible         =   0   'False
         Width           =   2640
         _ExtentX        =   4657
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loja:"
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
         Height          =   210
         Index           =   1
         Left            =   80
         TabIndex        =   32
         Top             =   645
         Visible         =   0   'False
         Width           =   390
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "De"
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
         Height          =   210
         Left            =   80
         TabIndex        =   26
         Top             =   285
         Width           =   210
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ate"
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
         Left            =   1680
         TabIndex        =   25
         Top             =   285
         Width           =   360
      End
   End
   Begin VB.Frame fraFornecedor 
      BackColor       =   &H00DDECEE&
      Height          =   660
      Left            =   120
      TabIndex        =   22
      Top             =   2880
      Width           =   5775
      Begin VB.TextBox CODFORN 
         Height          =   315
         Left            =   1080
         TabIndex        =   12
         Top             =   240
         Width           =   495
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Bindings        =   "RelPosEst.frx":1D2B
         Height          =   315
         Left            =   1560
         TabIndex        =   13
         Top             =   240
         Width           =   4095
         _ExtentX        =   7223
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
         Left            =   40
         TabIndex        =   23
         Top             =   285
         Width           =   1035
      End
   End
   Begin VB.Frame fraProdutos 
      BackColor       =   &H00DDECEE&
      Height          =   1095
      Left            =   120
      TabIndex        =   18
      Top             =   960
      Width           =   7815
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1035
         TabIndex        =   4
         Top             =   200
         Width           =   6645
      End
      Begin VB.TextBox CODGRUPO 
         Height          =   315
         Left            =   1035
         TabIndex        =   5
         Top             =   600
         Width           =   495
      End
      Begin VB.TextBox CODSUBGRUPO 
         Height          =   315
         Left            =   4965
         TabIndex        =   7
         Top             =   600
         Width           =   495
      End
      Begin MSDataListLib.DataCombo grupoatual 
         Bindings        =   "RelPosEst.frx":1D44
         Height          =   315
         Left            =   1530
         TabIndex        =   6
         Top             =   600
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "RelPosEst.frx":1D58
         Height          =   315
         Left            =   5475
         TabIndex        =   8
         Top             =   600
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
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
         Left            =   3870
         TabIndex        =   21
         Top             =   660
         Width           =   975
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
         TabIndex        =   20
         Top             =   660
         Width           =   585
      End
      Begin VB.Label Label1 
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
         TabIndex        =   19
         Top             =   245
         Width           =   675
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDECEE&
      Height          =   975
      Left            =   120
      TabIndex        =   16
      Top             =   3600
      Width           =   7815
      Begin VB.CommandButton Command2 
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
         Left            =   4680
         Picture         =   "RelPosEst.frx":1D6F
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Imprime"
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
         Left            =   1920
         Picture         =   "RelPosEst.frx":2971
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   30
         TabIndex        =   17
         Top             =   120
         Width           =   7740
      End
   End
   Begin MSAdodcLib.Adodc MovEstoque 
      Height          =   330
      Left            =   345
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
      RecordSource    =   "select * from itensMovEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc VisaoEstoque 
      Height          =   330
      Left            =   -240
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from visaomovimentacao "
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
   Begin MSAdodcLib.Adodc gradeprodutos 
      Height          =   330
      Left            =   -240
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
      Height          =   330
      Left            =   0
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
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
   Begin MSAdodcLib.Adodc fornecedor 
      Height          =   330
      Left            =   -240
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
   Begin MSAdodcLib.Adodc Grupo 
      Height          =   330
      Left            =   -240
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
      Left            =   -240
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
   Begin VB.TextBox codfornreal 
      Height          =   315
      Left            =   -240
      TabIndex        =   0
      Top             =   4440
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSAdodcLib.Adodc paramentros 
      Height          =   330
      Left            =   0
      Top             =   4200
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
      RecordSource    =   "select * from ParRelatorios"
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
   Begin VB.TextBox codproduto 
      Height          =   240
      Left            =   120
      TabIndex        =   28
      Text            =   "Text2"
      Top             =   3960
      Visible         =   0   'False
      Width           =   930
   End
   Begin VB.Frame fraPrecos 
      BackColor       =   &H00DDECEE&
      Caption         =   "Tabela de Preços"
      Height          =   660
      Left            =   6000
      TabIndex        =   29
      Top             =   2160
      Visible         =   0   'False
      Width           =   1935
      Begin VB.ComboBox cbPrecos 
         Height          =   315
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   1695
      End
   End
   Begin MSAdodcLib.Adodc adoConsultas 
      Height          =   330
      Left            =   0
      Top             =   3840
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
      RecordSource    =   "select * from ParRelatorios"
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
   Begin Crystal.CrystalReport visao 
      Left            =   0
      Top             =   4320
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "saldoestoque.rpt"
      WindowBorderStyle=   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc Fabricantes 
      Height          =   330
      Left            =   0
      Top             =   4080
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
      RecordSource    =   "SELECT * FROM fabricante WHERE codigo=0"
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
   Begin MSAdodcLib.Adodc adoLojas 
      Height          =   330
      Left            =   6840
      Top             =   3840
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
      RecordSource    =   "select * from Lojas ORDER BY codigo"
      Caption         =   ""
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
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Parâmetros da Consulta"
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
      Left            =   240
      TabIndex        =   27
      Top             =   120
      Width           =   4125
   End
End
Attribute VB_Name = "RelPosEst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public tipo As String

Private Sub cbPrecos_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
    If KeyAscii = 13 Then
        If Len(Trim(cbPrecos.Text)) > 0 Then
            If fraFornecedor.Visible = True Then
                CODFORN.SetFocus
            Else
                Command1.SetFocus
            End If
        End If
    End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbPrecos_LostFocus()
If fraPrecos.Visible = True Then
    If Len(Trim(cbPrecos.Text)) = 0 Then
        MsgBox "Informe a tabela de preços para a consulta"
    End If
End If
End Sub

Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      fornecedor.Refresh
      With fornecedor.Recordset
           If .RecordCount = 0 Then
              MsgBox "Fornecedor não encontrado", vbInformation, "Consulta aos Fornecedores"
              CODFORN = ""
           Else
              DataCombo2 = !Nome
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

Private Sub CODSUBGRUPO_GotFocus()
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
                    If fraFornecedor.Visible = False And fraPrecos.Visible = True Then
                        cbPrecos.SetFocus
                    ElseIf fraFornecedor.Visible = True Then
                        CODFORN.SetFocus
                    Else
                        Command1.SetFocus
                    End If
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

Private Sub Command1_Click()
On Error GoTo dfkjgfkj
Dim codpreco As Integer

VisaoEstoque.Refresh
With VisaoEstoque.Recordset
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
             .Delete
             .MoveNext
       Wend
    End If
End With
ret = visao.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
 
If tipo = "POSESTOQUE" Or tipo = "ROTATIVIDADE" Then
        adoConsultas.RecordSource = "SELECT * FROM Tabeladepreco WHERE Descricao = '" & cbPrecos & "' AND Loja=" & Form1.lojaAtual.Recordset!codigo
        adoConsultas.Refresh
        With adoConsultas.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                codpreco = !CHAVEUNICA
            Else
                MsgBox "Informe a tabela de Preço.", vbInformation, "Dinnamus"
                cbPrecos.SetFocus
                Exit Sub
            End If
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                visao.SelectionFormula = "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
            Else
                visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
            End If
            visao.RetrieveDataFiles
        Else
            visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "1=1", "{forneceproduto.codigoforn}=" & (codfornreal)) & " AND {CADPRODUTO.LOJA}=" & Form1.lojaAtual.Recordset!codigo & " AND {Itenstabelapreco.Codigo}=" & codpreco
            visao.RetrieveDataFiles
        End If
        
ElseIf tipo = "MOVIESTOQUE" Then

        With paramentros.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          .Delete
                          .MoveNext
                Wend
             End If
            .AddNew
            !codigo = Form1.lojaAtual.Recordset!codigo
            !Datai = Datai
            !Dataf = Dataf
            .Update
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                visao.SelectionFormula = "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            Else
                visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            End If
            visao.RetrieveDataFiles
        Else
            visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{CADPRODUTO.LOJA}=" & Form1.lojaAtual.Recordset!codigo & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            visao.RetrieveDataFiles
        End If
ElseIf tipo = "ENTRADASAIDA" Then
        With paramentros.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          .Delete
                          .MoveNext
                Wend
             End If
            .AddNew
            !codigo = Form1.lojaAtual.Recordset!codigo
            !Datai = Datai
            !Dataf = Dataf
            .Update
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                visao.SelectionFormula = "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            Else
                visao.SelectionFormula = IIf(Check1.Value = 0, "{itensgradeproduto.estoqueinicial}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            End If
            visao.RetrieveDataFiles
        Else
            visao.SelectionFormula = IIf(Check1.Value = 0, "{itensgradeproduto.estoqueinicial}>0 AND ", "") & IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{CADPRODUTO.LOJA}=" & Form1.lojaAtual.Recordset!codigo & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            visao.RetrieveDataFiles
        End If
ElseIf tipo = "TRANSFERENCIAS" Then
        If Trim(dcLojas.Text) <> "TODAS" Then
            With adoLojas.Recordset
                 .Find "nome Like '" & Trim(dcLojas.Text) & "%'"
                 If .AbsolutePosition < 0 Then
                    MsgBox "Loja não Encontrada."
                    dcLojas.SetFocus
                    Exit Sub
                 End If
            End With
        End If
        With paramentros.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          .Delete
                          .MoveNext
                Wend
             End If
            .AddNew
            !codigo = Form1.lojaAtual.Recordset!codigo
            !Datai = Datai
            !Dataf = Dataf
            .Update
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                visao.SelectionFormula = "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND {DadosTransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {DadosTransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# " & IIf(Trim(dcLojas.Text) = "TODAS", "", " AND {DadosTransf.lojadestino}=" & adoLojas.Recordset!codigo) & " AND {DadosTransf.loja}=" & Form1.vCodigoLoja
            Else
                visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {DadosTransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {DadosTransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#  " & IIf(Trim(dcLojas.Text) = "TODAS", "", " AND {DadosTransf.lojadestino}=" & adoLojas.Recordset!codigo) & " AND {DadosTransf.loja}=" & Form1.vCodigoLoja
            End If
        Else
            visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & IIf(Trim(CODFORN) = 0, "", " and {forneceproduto.codigoforn}=" & (codfornreal) & " ") & IIf(Trim(dcLojas.Text) = "TODAS", "", " AND {DadosTransf.lojadestino}=" & adoLojas.Recordset!codigo) & " AND {DadosTransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {DadosTransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#" & " AND {DadosTransf.loja}=" & Form1.vCodigoLoja
        End If
        If Check1.Value = 1 Then
            visao.ReportFileName = "RelDetalhesTransfLoja.rpt"
        Else
            visao.ReportFileName = "RelTransfLoja.rpt"
        End If
        visao.RetrieveDataFiles
ElseIf tipo = "SEMMOVIMENTO" Then
        With paramentros.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          .Delete
                          .MoveNext
                Wend
             End If
            .AddNew
            !codigo = Form1.lojaAtual.Recordset!codigo
            !Datai = Datai
            !Dataf = Dataf
            .Update
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                visao.SelectionFormula = IIf(Check1.Value = 0, "{itensgradeproduto.estoqueinicial}>0 AND ", "") & "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND isnull({vw_rotatividade_venda.ultima_venda})=TRUE OR {vw_rotatividade_venda.ultima_venda}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividade_venda.ultima_venda}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            Else
                visao.SelectionFormula = IIf(Check1.Value = 0, "{itensgradeproduto.estoqueinicial}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND isnull({vw_rotatividade_venda.ultima_venda})=TRUE OR  {vw_rotatividade.ultima_venda}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividade_venda.ultima_venda}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            End If
            visao.RetrieveDataFiles
        Else
            visao.SelectionFormula = IIf(Check1.Value = 0, "{itensgradeproduto.estoqueinicial}>0 AND ", "") & IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{cadproduto.LOJA}=" & Form1.lojaAtual.Recordset!codigo & " AND isnull({vw_rotatividade_venda.ultima_venda})=TRUE OR {vw_rotatividade_venda.ultima_venda}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividade_venda.ultima_venda}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            visao.RetrieveDataFiles
        End If
ElseIf tipo = "SEMTRANSFERENCIA" Then
        With paramentros.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          .Delete
                          .MoveNext
                Wend
             End If
            .AddNew
            !codigo = Form1.lojaAtual.Recordset!codigo
            !Datai = Datai
            !Dataf = Dataf
            .Update
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadetransf.estoque}>0 AND ", "") & "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND isnull({vw_rotatividadetransf.data})=TRUE OR {vw_rotatividadetransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadetransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            Else
                visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadetransf.estoque}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND isnull({vw_rotatividadetransf.data})=TRUE OR {vw_rotatividadetransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadetransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            End If
            visao.RetrieveDataFiles
        Else
            visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadetransf.estoque}>0 AND ", "") & IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{cadproduto.LOJA}=" & Form1.lojaAtual.Recordset!codigo & " AND isnull({vw_rotatividadetransf.data})=TRUE OR {vw_rotatividadetransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadetransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            visao.RetrieveDataFiles
        End If
ElseIf tipo = "SEMCOMPRA" Then
        With paramentros.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          .Delete
                          .MoveNext
                Wend
             End If
            .AddNew
            !codigo = Form1.lojaAtual.Recordset!codigo
            !Datai = Datai
            !Dataf = Dataf
            .Update
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadecompra.estoque}>0 AND ", "") & "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND isnull({vw_rotatividadecompra.data})=TRUE OR {vw_rotatividadecompra.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadecompra.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            Else
                visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadecompra.estoque}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND isnull({vw_rotatividadecompra.data})=TRUE OR {vw_rotatividadecompra.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadecompra.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & Form1.lojaAtual.Recordset!codigo
            End If
            visao.RetrieveDataFiles
        Else
            visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadecompra.estoque}>0 AND ", "") & IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{cadproduto.LOJA}=" & Form1.lojaAtual.Recordset!codigo & " AND isnull({vw_rotatividadecompra.data})=TRUE OR {vw_rotatividadecompra.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadecompra.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            visao.RetrieveDataFiles
        End If
ElseIf tipo = "Vemdas_Geral" Then
        If Len(Trim(cbPrecos.Text)) > 0 Then
            adoConsultas.RecordSource = "SELECT * FROM Tabeladepreco WHERE Descricao = '" & cbPrecos & "' AND Loja=" & Form1.lojaAtual.Recordset!codigo
            adoConsultas.Refresh
            With adoConsultas.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                    codpreco = !CHAVEUNICA
                End If
            End With
            With paramentros.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                              .Delete
                              .MoveNext
                    Wend
                 End If
                .AddNew
                !codigo = Form1.lojaAtual.Recordset!codigo
                !Datai = Datai
                !Dataf = Dataf
                .Update
            End With
            If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
                If Text1 Like "*<< GERAL >>*" Then
                    visao.SelectionFormula = "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
                Else
                    visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
                End If
            Else
                visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & IIf(Val(CODGRUPO) = 0, "{CADPRODUTO.GRUPO}<>0 ", "{CADPRODUTO.GRUPO}=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0, " and {cadproduto.subgrupo}<>0 ", " and {cadproduto.subgrupo}=" & (CODSUBGRUPO)) & " AND {Itenstabelapreco.Codigo}=" & codpreco & " AND {CADPRODUTO.LOJA}=" & Form1.lojaAtual.Recordset!codigo
            End If
            visao.RetrieveDataFiles
        Else
            MsgBox "Informe a tabela de preços para a consulta"
            cbPrecos.SetFocus
            Exit Sub
        End If
ElseIf tipo = "Vemdas_Fornecedor" Then
        If Len(Trim(cbPrecos.Text)) > 0 Then
            Dim codTabPreco As Integer
            adoConsultas.RecordSource = "SELECT * FROM Tabeladepreco WHERE Descricao = '" & cbPrecos & "' AND Loja=" & Form1.lojaAtual.Recordset!codigo
            adoConsultas.Refresh
            With adoConsultas.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                    codTabPreco = !CHAVEUNICA
                End If
            End With
            With paramentros.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                              .Delete
                              .MoveNext
                    Wend
                 End If
                .AddNew
                !codigo = Form1.lojaAtual.Recordset!codigo
                !Datai = Datai
                !Dataf = Dataf
                .Update
            End With
            If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
                If Text1 Like "*<< GERAL >>*" Then
                    visao.SelectionFormula = "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codTabPreco
                Else
                    visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codTabPreco
                End If
            Else
                visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & IIf(Val(CODGRUPO) = 0, "{CADPRODUTO.GRUPO}<>0 ", "{CADPRODUTO.GRUPO}=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0, " and {cadproduto.subgrupo}<>0 ", " and {cadproduto.subgrupo}=" & (CODSUBGRUPO)) & IIf(Trim(CODFORN) = 0, " and {forneceproduto.codigoforn}<>0", " AND {forneceproduto.codigoforn}=" & (codfornreal)) & " AND {Itenstabelapreco.Codigo}=" & codTabPreco & " AND {CADPRODUTO.LOJA}=" & Form1.lojaAtual.Recordset!codigo
            End If
            visao.RetrieveDataFiles
        Else
            MsgBox "Informe a tabela de preços para a consulta"
            cbPrecos.SetFocus
            Exit Sub
        End If
End If
 
visao.WindowShowPrintSetupBtn = True
visao.WindowState = crptMaximized
visao.Action = 1


Exit Sub
dfkjgfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
       txCodFabric.SetFocus
    Else
      With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !codigo
                      txCodFabric.SetFocus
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
Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !CHAVEUNICA
             subgrupo.RecordSource = "select * from subgrupo where DESCRICAO IS NOT NULL AND DESCRICAO <> '' AND codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where DESCRICAO IS NOT NULL AND DESCRICAO <> '' AND codgrupo=null"
             subgrupo.Refresh
          End If
End With
Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       Command1.SetFocus
    Else
       With fornecedor.Recordset
            .MoveFirst
            .Find ("Nome='" & DataCombo2 & "'")
            If .RecordCount = 0 Then
                MsgBox "Fornecedor não cadastrado", vbInformation, "Consulta aos Fornecedores"
                DataCombo2 = ""
            Else
                CODFORN = !codigo
                codfornreal = !idunico
                Command1.SetFocus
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
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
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

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub dataf_GotFocus()
If fraData.Visible = True Then
    Dataf.SelStart = 0
    Dataf.SelLength = Len(Dataf)
End If
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcLojas.Visible = True Then
            dcLojas.SetFocus
        Else
            Text1.SetFocus
        End If
    End If
End Sub

Private Sub dcLojas_GotFocus()
    If fraData.Visible = True Then
        dcLojas.SelStart = 0
        dcLojas.SelLength = Len(dcLojas)
    End If
End Sub

Private Sub dcLojas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text1.SetFocus
    End If
    KeyAscii = 0
End Sub

Private Sub dcLojas_LostFocus()
    If fraData.Visible = True Then
        If Len(Trim(dcLojas.Text)) <= 0 Then
            dcLojas.Text = "TODAS"
        End If
    End If
End Sub


Private Sub dataf_LostFocus()
If fraData.Visible = True Then
    If Not IsDate(Dataf) And Len(Trim(Dataf)) > 0 Then
        MsgBox "Digite um data valida"
    End If
End If
End Sub

Private Sub datai_GotFocus()
If fraData.Visible = True Then
    Datai.SelStart = 0
    Datai.SelLength = Len(Datai)
End If
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Dataf.SetFocus
End If
End Sub

Private Sub datai_LostFocus()
If fraData.Visible = True Then
    If Not IsDate(Datai) And Len(Trim(Datai)) > 0 Then
        MsgBox "Digite um data valida"
    End If
End If
End Sub

Private Sub Form_Activate()
On Error GoTo djkdfkj

lblLabels(1).Visible = False
dcLojas.Visible = False
fraData.Top = 120
fraData.Left = 4680
fraData.Height = 680
fraData.Width = 3255

If tipo = "ROTATIVIDADE" Or tipo = "MOVIESTOQUE" Or tipo = "ENTRADASAIDA" Or tipo = "TRANSFERENCIAS" Or SEMMOVIMENTO Then
    nRet = VerificaAcesso("RelMovEst")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
End If

    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If

adoConsultas.RecordSource = "SELECT Descricao FROM Tabeladepreco WHERE Loja=" & Form1.lojaAtual.Recordset!codigo
adoConsultas.Refresh
cbPrecos.Clear
If adoConsultas.Recordset.RecordCount > 0 Then
    adoConsultas.Recordset.MoveFirst
    While Not adoConsultas.Recordset.EOF
        cbPrecos.AddItem adoConsultas.Recordset!descricao
        adoConsultas.Recordset.MoveNext
    Wend
End If

Fabricantes.RecordSource = "SELECT * FROM fabricante WHERE nome IS NOT NULL AND nome <> '' AND loja=" & Form1.lojaAtual.Recordset!codigo
Fabricantes.Refresh

fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE nome IS NOT NULL AND nome <> '' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
fornecedor.Refresh

paramentros.Refresh
If tipo = "POSESTOQUE" Or tipo = "ROTATIVIDADE" Then
        
        If tipo = "POSESTOQUE" Then
        Me.Caption = "Relatorio de Posicao de Estoque"
        visao.ReportFileName = "saldoestoque.rpt"
        Else
        Me.Caption = "Rotatividade de Estoque"
        visao.ReportFileName = "rotatividade.rpt"
        End If
        fraData.Visible = False
        fraFornecedor.Width = 7815
        fraPrecos.Visible = True
        DataCombo2.Width = 6135
ElseIf tipo = "Vemdas_Geral" Then
        visao.ReportFileName = "DemonstrativoDeVendasECusto.rpt"
        Me.Caption = "Demostrativo Geral de Vendas"
        fraPrecos.Visible = True
        fraFornecedor.Visible = False
        DataCombo2 = "TODOS"
        CODFORN = 0
ElseIf tipo = "Vemdas_Fornecedor" Then
        fraPrecos.Visible = True
        Me.Caption = "Demostrativo Geral de Vendas"
        visao.ReportFileName = "DemonstrativoDeVendasECustoPorFornecedor.rpt"
        Me.Caption = "Demostrativo de Vendas por Fornecedor"
ElseIf tipo = "MOVIESTOQUE" Then
        visao.ReportFileName = "MovEstoque.rpt"
        Me.Caption = "Relatorio de Movimentação de Estoque"
        Check1.Visible = True
ElseIf tipo = "ENTRADASAIDA" Then
        visao.ReportFileName = "RelEstoqueES.rpt"
        Me.Caption = "Relatorio de Entradas e Saídas no Estoque"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
        
ElseIf tipo = "SEMMOVIMENTO" Then
        visao.ReportFileName = "ProdSemMovimento.rpt"
        Me.Caption = "Relatorio de Produtos sem Rotatividade de Vendas"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
        fraData.Caption = "Período"
ElseIf tipo = "SEMTRANSFERENCIA" Then
        visao.ReportFileName = "ProdSemTransferencia.rpt"
        Me.Caption = "Relatorio de Produtos sem Transferências"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
        fraData.Caption = "Período"
ElseIf tipo = "TRANSFERENCIAS" Then
        Me.Caption = "Relatorio de Transferências entre Lojas"
        Check1.Visible = True
        adoLojas.Refresh
        Check1.Caption = "Relatório Detalhado"
        fraData.Visible = True
        lblLabels(1).Visible = True
        dcLojas.Visible = True
        fraData.Top = 0
        fraData.Left = 4688
        fraData.Height = 975
        fraData.Width = 3255
ElseIf tipo = "SEMCOMPRA" Then
        visao.ReportFileName = "ProdSemCompra.rpt"
        Me.Caption = "Relatorio de Produtos sem compras recentes"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
        fraData.Caption = "Período"
End If


Grupo.RecordSource = "SELECT * FROM GRUPO WHERE DESCRICAO IS NOT NULL AND DESCRICAO <> '' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
Grupo.Refresh

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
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
                   CODGRUPO = !codigo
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

Private Sub Text1_GotFocus()
Text1.SelStart = 0
Text1.SelLength = Len(Text1)
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo rrrtkj
If KeyAscii = 13 Then
   If Len(Trim(Text1)) = 0 Or Trim(Text1) = "TODOS" Then
      Text1 = "TODOS"
      CODGRUPO.SetFocus
      Exit Sub
   End If
   produtos.Refresh

                          If Trim(Text1) Like "*#*" And InStr(1, Text1, " ") = 0 Then
                                codproduto = 0
                                gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE REFERENCIA ='" & Text1 & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                gradeprodutos.Refresh
                                If gradeprodutos.Recordset.RecordCount <= 0 Then
                                   If gradeprodutos.Recordset.RecordCount = 0 Then
                                      gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE CODBARRAINT ='" & Val(Text1) & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                      gradeprodutos.Refresh
                                      If gradeprodutos.Recordset.RecordCount <= 0 Then
                                         If gradeprodutos.Recordset.RecordCount = 0 Then
                                            gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE CODBARRAFORN ='" & Text1 & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                            gradeprodutos.Refresh
                                            If gradeprodutos.Recordset.RecordCount <= 0 Then
                                               If gradeprodutos.Recordset.RecordCount = 0 Then
                                                  If Len(Trim(Text1)) < 10 Then
                                                     produtos.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " and codigo=" & Val(Text1) '& "'" ' and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                                     produtos.Refresh
                                                     With produtos.Recordset
                                                         If .RecordCount = 0 Then
                                                            MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                            Text1 = ""
                                                            Exit Sub
                                                          End If
                                                          gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO, itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE itensgradeproduto.codigo=" & produtos.Recordset!CHAVEUNICA & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!codigo
                                                          gradeprodutos.Refresh
                                                        End With
                                                     Else
                                                         MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                         Text1 = ""
                                                         Exit Sub
                                                     End If
                                                  End If
                                               End If
                                         End If
                                       End If
                                   End If
                                End If
                            
                                 If gradeprodutos.Recordset.RecordCount > 0 Then
                                    produtos.RecordSource = "select * from cadproduto where chaveunica=" & Val(gradeprodutos.Recordset!codigo) & " and loja=" & Form1.lojaAtual.Recordset!codigo
                                    produtos.Refresh
                                    codproduto = gradeprodutos.Recordset!CHAVEUNICA
                                    Text1 = produtos.Recordset!codigo & " - " & produtos.Recordset!Nome & "  " & IIf(IsNull(gradeprodutos.Recordset!COR), "", gradeprodutos.Recordset!COR) & "  " & IIf(IsNull(gradeprodutos.Recordset!tamanho), "", gradeprodutos.Recordset!tamanho)
                                 Else
                                    produtos.RecordSource = "select * from cadproduto where codigo=" & Val(Text1) & " and loja=" & Form1.lojaAtual.Recordset!codigo
                                    produtos.Refresh
                                    If produtos.Recordset.RecordCount = 0 Then
                                        MsgBox "Não achou o produto"
                                        Text1 = ""
                                        Exit Sub
                                    Else
                                       produtos.Recordset.MoveFirst
                                       codproduto = produtos.Recordset!codigo
                                       Text1 = produtos.Recordset!codigo & " - " & produtos.Recordset!Nome & " << GERAL >> "
                                    End If
                                 End If
                             Else
                             If Len(Trim(Text1)) > 0 Then
                                    ListProdPos.tipo = "Posição"
                                    ListProdPos.Show 1
                                    Command1.SetFocus
                                    Exit Sub
                              Else
                                  Command1.SetFocus
                             End If
                                    
                                    
                             End If
Command1.SetFocus
End If
Exit Sub
rrrtkj:
MsgBox Err.Description
Resume Next
End Sub


Private Sub txCodFabric_KeyPress(KeyAscii As Integer)
On Error GoTo rrrtkj

If KeyAscii = 13 Then
   If Len(Trim(txCodFabric)) = 0 Or Val(txCodFabric) = 0 Then
       dcNomeFabric.SetFocus
   Else
      With Fabricantes.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(txCodFabric) & "'")
                If .EOF Then
                    MsgBox "Fabricante não cadastrado", vbInformation, "Consulta de Fabricantes"
                    txCodFabric = ""
                Else
                    dcNomeFabric = !Nome
                    If fraPrecos.Visible = True Then
                        cbPrecos.SetFocus
                    Else
                        If fraFornecedor.Visible = True Then
                            CODFORN.SetFocus
                        Else
                            Command1.SetFocus
                        End If
                    End If
                End If
      End With
   End If
End If
Exit Sub
rrrtkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcNomeFabric_KeyPress(KeyAscii As Integer)
On Error GoTo rrrtkj

If KeyAscii = 13 Then
   If Len(Trim(dcNomeFabric)) = 0 Or Trim(dcNomeFabric) = "TODOS" Then
        dcNomeFabric = "TODOS"
        txCodFabric = 0
        If fraPrecos.Visible = True Then
            cbPrecos.SetFocus
        Else
            If fraFornecedor.Visible = True Then
                CODFORN.SetFocus
            Else
                Command1.SetFocus
            End If
        End If
   Else
      With Fabricantes.Recordset
        .MoveFirst
        .Find ("Nome='" & dcNomeFabric & "'")
        If .EOF Then
           MsgBox "Fabricante não cadastrado", vbInformation, "Consulta de Fabricantes"
           dcNomeFabric = ""
        Else
            txCodFabric = !codigo
            If fraPrecos.Visible = True Then
                cbPrecos.SetFocus
            Else
                If fraFornecedor.Visible = True Then
                    CODFORN.SetFocus
                Else
                    Command1.SetFocus
                End If
            End If
        End If
      End With
   End If
End If
Exit Sub
rrrtkj:
MsgBox Err.Description
Resume Next
End Sub

