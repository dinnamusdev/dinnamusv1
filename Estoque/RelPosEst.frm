VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelPosEst 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Movimentação de Posição do Estoque"
   ClientHeight    =   5160
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8325
   Icon            =   "RelPosEst.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   8325
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame frameSituacaoEstoque 
      BackColor       =   &H00DDECEE&
      Caption         =   "Situacao Estoque"
      Height          =   660
      Left            =   5970
      TabIndex        =   39
      Top             =   3540
      Visible         =   0   'False
      Width           =   2190
      Begin VB.ComboBox cbSituacaoEstoque 
         Height          =   315
         ItemData        =   "RelPosEst.frx":1CFA
         Left            =   120
         List            =   "RelPosEst.frx":1D0A
         TabIndex        =   36
         Top             =   240
         Width           =   1905
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Height          =   660
      Left            =   105
      TabIndex        =   34
      Top             =   3525
      Width           =   5775
      Begin MSDataListLib.DataCombo dcFilial 
         Height          =   315
         Left            =   1110
         TabIndex        =   35
         Top             =   195
         Width           =   4590
         _ExtentX        =   8096
         _ExtentY        =   556
         _Version        =   393216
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
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Filial"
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
         Left            =   120
         TabIndex        =   37
         Top             =   270
         Width           =   360
      End
   End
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
         Bindings        =   "RelPosEst.frx":1D31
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
      Left            =   135
      TabIndex        =   3
      Top             =   570
      Visible         =   0   'False
      Width           =   3465
   End
   Begin VB.Frame fraData 
      BackColor       =   &H00DDECEE&
      Caption         =   "Período"
      Height          =   1035
      Left            =   4335
      TabIndex        =   24
      Top             =   0
      Width           =   3870
      Begin MSMask.MaskEdBox datai 
         Height          =   300
         Left            =   825
         TabIndex        =   1
         Top             =   210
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
         Left            =   2370
         TabIndex        =   2
         Top             =   210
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
         Bindings        =   "RelPosEst.frx":1D4B
         Height          =   315
         Left            =   825
         TabIndex        =   33
         Top             =   555
         Visible         =   0   'False
         Width           =   2610
         _ExtentX        =   4604
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         BoundColumn     =   "CODIGO"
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
         Left            =   75
         TabIndex        =   32
         Top             =   600
         Visible         =   0   'False
         Width           =   1005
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
         Left            =   1995
         TabIndex        =   25
         Top             =   255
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
         Bindings        =   "RelPosEst.frx":1D62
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
      Width           =   8085
      Begin VB.CheckBox chkGeral 
         BackColor       =   &H00DDECEE&
         Caption         =   "Exibir Toda a Grade"
         Height          =   255
         Left            =   5730
         TabIndex        =   38
         Top             =   225
         Width           =   1890
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1035
         TabIndex        =   4
         Top             =   200
         Width           =   4485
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
         Bindings        =   "RelPosEst.frx":1D7B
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
         Bindings        =   "RelPosEst.frx":1D8F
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
      Top             =   4155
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
         Picture         =   "RelPosEst.frx":1DA6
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
         Picture         =   "RelPosEst.frx":29A8
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   15
         TabIndex        =   17
         Top             =   105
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   555
      Top             =   4575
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   285
      Top             =   4140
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   630
      Top             =   3960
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   345
      Top             =   4110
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   405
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
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   255
      TabIndex        =   0
      Top             =   4320
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSAdodcLib.Adodc paramentros 
      Height          =   330
      Left            =   495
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   705
      TabIndex        =   28
      Text            =   "Text2"
      Top             =   4365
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
      Width           =   2190
      Begin VB.ComboBox cbPrecos 
         Height          =   315
         ItemData        =   "RelPosEst.frx":363C
         Left            =   120
         List            =   "RelPosEst.frx":363E
         TabIndex        =   11
         Top             =   240
         Width           =   1905
      End
   End
   Begin MSAdodcLib.Adodc adoConsultas 
      Height          =   330
      Left            =   555
      Top             =   4110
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   690
      Top             =   3960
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
      Left            =   495
      Top             =   3960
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   6510
      Top             =   4275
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      Left            =   75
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
Private pProduto As New FUNCOES_EXTRAS.Produto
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

Private Sub cbSituacaoEstoque_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Command1.SetFocus
End If
End Sub

Private Sub chkGeral_Click()
On Error GoTo dkjfdkj

If chkGeral.Value = 1 Then
    If Len(Trim(codproduto)) > 0 Then
       Text1 = pProduto.CP_Codigo & " - " & pProduto.CP_Nome & " << GERAL >> "
       codproduto = pProduto.CP_Codigo
       'Text1 = Text1 & "<< GERAL >>"
    End If
Else
    If Len(Trim(codproduto)) > 0 Then
       Text1 = ""
       codproduto = ""
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
End Sub

Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & RetornaCodigoLojaMatriz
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
If tipo <> "ESTOQUEPORFILIALSAI" And tipo <> "ESTOQUEPORFILIALENT" Then
    If dcFilial <> "<< Local Padrão >>" And Not IsNumeric(dcFilial.BoundText) Then
       dcFilial = "<< Local Padrão >>"
    End If
End If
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

If Trim(CODGRUPO) = "" Then
    grupoatual = "TODOS"
    CODGRUPO = 0
End If

If Len(Trim(CODSUBGRUPO)) = 0 Then
    DataCombo1 = "TODOS"
    CODSUBGRUPO = 0
End If

If Len(Trim(txCodFabric)) = 0 Then
   dcNomeFabric = "TODOS"
   txCodFabric = 0
End If

If Len(Trim(CODFORN)) = 0 Then
   DataCombo2 = "TODOS"
 
   CODFORN = 0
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
    !codigo = RetornaCodigoLojaMatriz
    !Datai = IIf(IsDate(Datai), Datai, Date)
    !Dataf = IIf(IsDate(Dataf), Dataf, Date)
    If tipo = "ESTOQUEPORFILIALENT" Or tipo = "ESTOQUEPORFILIALSAI" Then
       !partextoG = dcLojas.BoundText
       If tipo = "ESTOQUEPORFILIALENT" Then
          !PARTEXTO1 = "E"
       Else
          !PARTEXTO1 = "S"
       End If
    End If
    .Update
End With
 
 
If tipo = "POSESTOQUE" Or tipo = "MuiltiFilial_saldoestoque" Or tipo = "PLANILHA_COLETAGEM" Then
        If Len(Trim(cbPrecos)) = 0 Then
           cbPrecos.ListIndex = 0
        End If
        adoConsultas.RecordSource = "SELECT * FROM Tabeladepreco WHERE Descricao = '" & cbPrecos & "' AND Loja=" & RetornaCodigoLojaMatriz
        adoConsultas.Refresh
        With adoConsultas.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                codpreco = !CHAVEUNICA
            End If
        End With
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                Visao.SelectionFormula = "{CADPRODUTO.codigo}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
            Else
                Visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
            End If
            Visao.RetrieveDataFiles
        Else
            Visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & IIf(Val(CODGRUPO) = 0, " 1=1 ", "{CADPRODUTO.GRUPO}" & "=" & (CODGRUPO)) & " and " & IIf(Val(CODSUBGRUPO) = 0, " 1=1 ", " {cadproduto.subgrupo} =" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "1=1", "{forneceproduto.codigoforn}=" & (codfornreal)) & " AND {CADPRODUTO.LOJA}=" & RetornaCodigoLojaMatriz & " AND {Itenstabelapreco.Codigo}=" & codpreco
            Visao.RetrieveDataFiles
        End If
ElseIf tipo = "MOVIESTOQUE" Then
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                Visao.SelectionFormula = "{CADPRODUTO.codigo}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            Else
                Visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            End If
            Visao.RetrieveDataFiles
        Else
            Visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & IIf(Val(CODGRUPO) = 0, " 1=1 ", "{CADPRODUTO.GRUPO}=" & CODGRUPO & "") & " and   " & IIf(Val(CODSUBGRUPO) = 0, " 1=1 ", "{cadproduto.subgrupo}=" & CODSUBGRUPO) & "  and " & IIf(Trim(CODFORN) = 0, " 1=1 ", "{forneceproduto.codigoforn}=" & codfornreal) & " AND " & "{CADPRODUTO.LOJA}=" & RetornaCodigoLojaMatriz & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            Visao.RetrieveDataFiles
        End If
        
        If Len(Trim(dcFilial)) > 0 And dcFilial <> "<< Local Padrão >>" Then
            Visao.SelectionFormula = Visao.SelectionFormula & " and {dadosmoviestoque.codigofilial}=" & dcFilial.BoundText
        End If
ElseIf tipo = "ENTRADASAIDA" Then
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                Visao.SelectionFormula = "{CADPRODUTO.codigo}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            Else
                Visao.SelectionFormula = IIf(Check1.Value = 0, "{itensgradeproduto.estoqueinicial}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {itensmovestoque.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {itensmovestoque.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            End If
            Visao.RetrieveDataFiles
        Else
            Visao.SelectionFormula = "{CADPRODUTO.LOJA}=" & RetornaCodigoLojaMatriz & " AND {itensmovestoque.data}>=#" & Format(Datai, "mm/dd/yyyy") & "# and {itensmovestoque.data}<=#" & Format(Dataf, "mm/dd/yyyy") & "# " & IIf(Check1.Value = 0, " and {itensgradeproduto.estoqueinicial}>0  ", "") & IIf(Val(txCodFabric) = 0, "", " and {cadproduto.FABRICANTE}=" & txCodFabric) & IIf(Val(CODGRUPO) = 0, "", " and {CADPRODUTO.GRUPO}=" & (CODGRUPO)) & IIf(Val(CODSUBGRUPO) = 0, "", " and {cadproduto.subgrupo}=" & CODSUBGRUPO) & IIf(Trim(CODFORN) = 0, "", "and {forneceproduto.codigoforn}=" & codfornreal & "")
            Visao.RetrieveDataFiles
        End If

ElseIf tipo = "TRANSFERENCIAS" Or tipo = "TRANSF_POR_PRODUTO" Or tipo = "ESTOQUEPORFILIALENT" Or tipo = "ESTOQUEPORFILIALSAI" Then
        If tipo = "ESTOQUEPORFILIALSAI" Or tipo = "ESTOQUEPORFILIALENT" Then
           Visao.ReportFileName = "MultiFilial_PosicaoEstoque_Sai.rpt"

           'visao.ParameterFields
  
        Else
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
            Dim FiltroAdicional As String
            If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
                If Text1 Like "*<< GERAL >>*" Then
                    FiltroAdicional = " AND {CADPRODUTO.codigo}=" & Val(codproduto) '& " AND {DadosTransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {DadosTransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# " & IIf(Trim(dcLojas.Text) = "TODAS", "", " AND {DadosTransf.lojadestino}=" & adoLojas.Recordset!codigo) & " AND {DadosTransf.loja}=" & vCodigoLoja
                Else
                    FiltroAdicional = " AND {itensgradeproduto.chaveunica}=" & Val(codproduto) '& " AND {DadosTransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {DadosTransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#  " & IIf(Trim(dcLojas.Text) = "TODAS", "", " AND {DadosTransf.lojadestino}=" & adoLojas.Recordset!codigo) & " AND {DadosTransf.loja}=" & vCodigoLoja
                End If
            End If
                
            Visao.SelectionFormula = "{DadosTransf.loja}=" & vCodigoLoja & "" & _
                                    IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric)) & _
                                    IIf(Val(CODGRUPO) = 0, "", "and {CADPRODUTO.GRUPO} =" & (CODGRUPO)) & _
                                    IIf(Val(CODSUBGRUPO) = 0, "", "and {cadproduto.subgrupo}=" & (CODSUBGRUPO)) & _
                                    IIf(Trim(CODFORN) = 0, "", " and {forneceproduto.codigoforn}=" & (codfornreal) & " ") & _
                                    IIf(Trim(dcFilial.Text) = "<< Local Padrão >>", "", " AND {DadosTransf.lojadestino}=" & dcFilial.BoundText) & _
                                    " AND {DadosTransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & _
                                    "# and {DadosTransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#" & _
                                    FiltroAdicional
            
            If tipo = "TRANSF_POR_PRODUTO" Then
                Visao.ReportFileName = "ResumoDeTransferenciaPorProduto.rpt"
            Else
                If Check1.Value = 1 Then
                    Visao.ReportFileName = "RelDetalhesTransfLoja.rpt"
                Else
                    Visao.ReportFileName = "RelTransfLoja.rpt"
                End If
            End If
        End If
ElseIf tipo = "SEMMOVIMENTO" Then
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividade.estoque}>0 AND ", "") & "{itensgradeproduto.codigo}=" & Val(codproduto) & " AND {vw_rotatividade.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividade.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            Else
                Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividade.estoque}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND isnull({vw_rotatividade.data})=TRUE OR  {vw_rotatividade.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividade.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            End If
            Visao.RetrieveDataFiles
        Else
            Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividade.estoque}>0 AND ", "") & IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{cadproduto.LOJA}=" & RetornaCodigoLojaMatriz & " AND isnull({vw_rotatividade.data})=TRUE OR {vw_rotatividade.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividade.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            Visao.RetrieveDataFiles
        End If
ElseIf tipo = "SEMTRANSFERENCIA" Then
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadetransf.estoque}>0 AND ", "") & "{CADPRODUTO.codigo}=" & Val(codproduto) & " AND {vw_rotatividadetransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadetransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            Else
                Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadetransf.estoque}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND isnull({vw_rotatividadetransf.data})=TRUE OR {vw_rotatividadetransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadetransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            End If
            Visao.RetrieveDataFiles
        Else
            Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadetransf.estoque}>0 AND ", "") & IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{cadproduto.LOJA}=" & RetornaCodigoLojaMatriz & " AND isnull({vw_rotatividadetransf.data})=TRUE OR {vw_rotatividadetransf.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadetransf.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            Visao.RetrieveDataFiles
        End If
ElseIf tipo = "SEMCOMPRA" Then
        If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
            If Text1 Like "*<< GERAL >>*" Then
                Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadecompra.estoque}>0 AND ", "") & "{CADPRODUTO.codigo}=" & Val(codproduto) & " AND {vw_rotatividadecompra.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadecompra.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            Else
                Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadecompra.estoque}>0 AND ", "") & "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND isnull({vw_rotatividadecompra.data})=TRUE OR {vw_rotatividadecompra.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadecompra.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "# and {cadproduto.loja}=" & RetornaCodigoLojaMatriz
            End If
            Visao.RetrieveDataFiles
        Else
            Visao.SelectionFormula = IIf(Check1.Value = 0, "{vw_rotatividadecompra.estoque}>0 AND ", "") & IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<> 0 ", "=" & (CODGRUPO)) & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<> 0 ", "=" & (CODSUBGRUPO)) & " and " & IIf(Trim(CODFORN) = 0, "", "{forneceproduto.codigoforn}=" & (codfornreal) & " AND ") & "{cadproduto.LOJA}=" & RetornaCodigoLojaMatriz & " AND isnull({vw_rotatividadecompra.data})=TRUE OR {vw_rotatividadecompra.data}>=#" & Month(Datai) & "/" & Day(Datai) & "/" & Year(Datai) & "# and {vw_rotatividadecompra.data}<=#" & Month(Dataf) & "/" & Day(Dataf) & "/" & Year(Dataf) & "#"
            Visao.RetrieveDataFiles
        End If
ElseIf tipo = "Vemdas_Geral" Then
        If Len(Trim(cbPrecos.Text)) > 0 Then
            adoConsultas.RecordSource = "SELECT * FROM Tabeladepreco WHERE Descricao = '" & cbPrecos & "' AND Loja=" & RetornaCodigoLojaMatriz
            adoConsultas.Refresh
            With adoConsultas.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                    codpreco = !CHAVEUNICA
                End If
            End With
            If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
                If Text1 Like "*<< GERAL >>*" Then
                    Visao.SelectionFormula = "{CADPRODUTO.codigo}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
                Else
                    Visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codpreco
                End If
            Else
                Visao.SelectionFormula = "{Itenstabelapreco.Codigo}=" & codpreco & " AND {CADPRODUTO.LOJA}=" & RetornaCodigoLojaMatriz & IIf(Val(txCodFabric) = 0, "", " and {cadproduto.FABRICANTE}=" & (txCodFabric)) & IIf(Val(CODGRUPO) = 0, "", " and {CADPRODUTO.GRUPO}=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0, "", " and {cadproduto.subgrupo}=" & (CODSUBGRUPO))
            End If
            Visao.RetrieveDataFiles
        Else
            MsgBox "Informe a tabela de preços para a consulta"
            cbPrecos.SetFocus
            Exit Sub
        End If
ElseIf tipo = "Vemdas_Fornecedor" Then
        If Len(Trim(cbPrecos.Text)) > 0 Then
            Dim codTabPreco As Integer
            adoConsultas.RecordSource = "SELECT * FROM Tabeladepreco WHERE Descricao = '" & cbPrecos & "' AND Loja=" & RetornaCodigoLojaMatriz
            adoConsultas.Refresh
            With adoConsultas.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                    codTabPreco = !CHAVEUNICA
                End If
            End With
            If Text1 <> "TODOS" And Len(Trim(codproduto)) > 0 Then
                If Text1 Like "*<< GERAL >>*" Then
                    Visao.SelectionFormula = "{CADPRODUTO.codigo}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codTabPreco
                Else
                    Visao.SelectionFormula = "{itensgradeproduto.chaveunica}=" & Val(codproduto) & " AND {Itenstabelapreco.Codigo}=" & codTabPreco
                End If
            Else
                'visao.SelectionFormula = IIf(Val(txCodFabric) = 0, "", "{cadproduto.FABRICANTE}=" & (txCodFabric) & " AND ") & IIf(Val(CODGRUPO) = 0, "{CADPRODUTO.GRUPO}<>0 ", "{CADPRODUTO.GRUPO}=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0, " and {cadproduto.subgrupo}<>0 ", " and {cadproduto.subgrupo}=" & (CODSUBGRUPO)) & IIf(Trim(CODFORN) = 0, " and {forneceproduto.codigoforn}<>0", " AND {forneceproduto.codigoforn}=" & (codfornreal)) & " AND {Itenstabelapreco.Codigo}=" & codTabPreco & " AND {CADPRODUTO.LOJA}=" & Form1.lojaAtual.Recordset!codigo
                    Visao.SelectionFormula = "{Itenstabelapreco.Codigo}=" & codTabPreco & " AND {CADPRODUTO.LOJA}=" & RetornaCodigoLojaMatriz & IIf(Val(txCodFabric) = 0, "", " and {cadproduto.FABRICANTE}=" & (txCodFabric)) & IIf(Val(CODGRUPO) = 0, "", " and {CADPRODUTO.GRUPO}=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0, "", " and {cadproduto.subgrupo}=" & (CODSUBGRUPO)) & IIf(Trim(CODFORN) = 0, "", " AND {forneceproduto.codigoforn}=" & (codfornreal))
            End If
            Visao.RetrieveDataFiles
        Else
            MsgBox "Informe a tabela de preços para a consulta"
            cbPrecos.SetFocus
            Exit Sub
        End If
End If
Dim nNumeroParametros As Integer



If tipo = "POSESTOQUE" Or tipo = "MuiltiFilial_saldoestoque" Or tipo = "PLANILHA_COLETAGEM" Then
   If tipo = "POSESTOQUE" Or tipo = "PLANILHA_COLETAGEM" Then
      If tipo = "PLANILHA_COLETAGEM" Then
         Visao.ReportFileName = "PLANILHA_COLETAGEM.RPT"
      Else
        Visao.ReportFileName = "SALDOESTOQUE.RPT"
      End If
      Visao.SelectionFormula = ""
'      visao.ReportFileName = "SALDO_teste.RPT"
      
      Visao.ParameterFields(0) = "@Filial;" & IIf(Not IsNumeric(dcFilial.BoundText), 0, dcFilial.BoundText) & ";true"
      Visao.ParameterFields(1) = "@Grupo;" & IIf(Len(Trim(CODGRUPO)) = 0, 0, CODGRUPO) & ";true"
      Visao.ParameterFields(2) = "@SubGrupo;" & IIf(Len(Trim(CODSUBGRUPO)) = 0, 0, CODSUBGRUPO) & ";true"
      Visao.ParameterFields(3) = "@Fornecedor;" & IIf(Len(Trim(codfornreal)) = 0, 0, codfornreal) & ";true"
      Visao.ParameterFields(4) = "@Produto;" & IIf(Text1 Like "*GERAL*", codproduto, "0") & ";true"
      Visao.ParameterFields(5) = "@Tabela;" & codpreco & ";true"
      Visao.ParameterFields(6) = "@Fabricante;" & IIf(Len(Trim(txCodFabric)) = 0, 0, txCodFabric) & ";true"
      Visao.ParameterFields(7) = "@IdGrade;" & IIf(Text1 Like "*GERAL*" Or Trim(Text1) = "TODOS", 0, codproduto) & ";true"
      Visao.ParameterFields(8) = "@TipoOpcao;" & cbSituacaoEstoque & ";true"
      Visao.SubreportToChange = "saldoestoque_tamanhos.rpt"
      
      Visao.StoredProcParam(0) = IIf(Not IsNumeric(dcFilial.BoundText), 0, dcFilial.BoundText)
      Visao.StoredProcParam(1) = IIf(Text1 Like "*GERAL*" Or Trim(Text1) = "TODOS", 0, codproduto)
      Visao.StoredProcParam(2) = IIf(Len(Trim(CODGRUPO)) = 0, 0, CODGRUPO)
      Visao.StoredProcParam(3) = IIf(Len(Trim(CODSUBGRUPO)) = 0, 0, CODSUBGRUPO)
      Visao.StoredProcParam(4) = IIf(Len(Trim(txCodFabric)) = 0, 0, txCodFabric)
      Visao.StoredProcParam(5) = "@IdGrade;" & IIf(Text1 Like "*GERAL*" Or Trim(Text1) = "TODOS", 0, codproduto)
      Visao.StoredProcParam(6) = codpreco
      Visao.StoredProcParam(7) = IIf(Len(Trim(codfornreal)) = 0, 0, codfornreal)
      Visao.StoredProcParam(8) = cbSituacaoEstoque
      
      
      
      
      'visao.ParameterFields(0) = "@Filial;" & IIf(Not IsNumeric(dcFilial.BoundText), 0, dcFilial.BoundText) & ";true"
      'visao.ParameterFields(1) = "@Grupo;" & IIf(Len(Trim(CODGRUPO)) = 0, 0, CODGRUPO) & ";true"
      'visao.ParameterFields(2) = "@SubGrupo;" & IIf(Len(Trim(CODSUBGRUPO)) = 0, 0, CODSUBGRUPO) & ";true"
      'visao.ParameterFields(3) = "@Fornecedor;" & IIf(Len(Trim(codfornreal)) = 0, 0, codfornreal) & ";true"
      'visao.ParameterFields(4) = "@Produto;" & IIf(Text1 Like "*GERAL*", codproduto, "0") & ";true"
      'visao.ParameterFields(5) = "@Tabela;" & codpreco & ";true"
      'visao.ParameterFields(6) = "@Fabricante;" & IIf(Len(Trim(txCodFabric)) = 0, 0, txCodFabric) & ";true"
      'visao.ParameterFields(7) = "@IdGrade;" & IIf(Text1 Like "*GERAL*" Or Trim(Text1) = "TODOS", 0, codproduto) & ";true"
      Visao.SubreportToChange = ""
      
      
   Else
        Visao.ParameterFields(0) = "@Filial;" & IIf(Not IsNumeric(dcFilial.BoundText), 0, dcFilial.BoundText) & ";true"
        
   End If
   
End If

 
If tipo = "ESTOQUEPORFILIALSAI" Or tipo = "ESTOQUEPORFILIALENT" Then
   Visao.ParameterFields(0) = "@dDataInicial;Date(" & Format(Datai, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
   Visao.ParameterFields(1) = "@dDataFinal;Date(" & Format(Dataf, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
   Visao.ParameterFields(2) = "@cCentroAdm;" & dcLojas.BoundText & ";True"
   Visao.ParameterFields(3) = "@cTipoMov;" & IIf(tipo = "ESTOQUEPORFILIALSAI", "S", "E") & ";true"
   Visao.ParameterFields(4) = "@nCodigoTabelaPreco;3;true"
End If
 
LogarRelatorio Visao

Visao.WindowShowPrintSetupBtn = True
Visao.WindowState = crptMaximized


Visao.Action = 1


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
       dcFilial.SetFocus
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
                dcFilial.SetFocus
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
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & RetornaCodigoLojaMatriz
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

Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 SendKeys "{tab}"
End If
End Sub

Private Sub dcFilial_LostFocus()
If Len(Trim(dcFilial)) = 0 Then
   dcFilial = "<< Local Padrão >>"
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
        If tipo = "ESTOQUEPORFILIALENT" Or tipo = "ESTOQUEPORFILIALSAI" Then
           Command1.SetFocus
        Else
           Text1.SetFocus
        End If
    End If
    KeyAscii = 0
End Sub

Private Sub dcLojas_LostFocus()
    If fraData.Visible = True Then
        If Len(Trim(dcLojas.Text)) <= 0 Or dcLojas = "TODAS" Then
            dcLojas.Text = "TODAS"
            Define_DataCombo_Filial Me, Form1.lojaAtual.Recordset.Fields("CODIGO").Value
        Else
            
            Define_DataCombo_Filial Me, dcLojas.BoundText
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
Define_DataCombo_Filial Me, Form1.lojaAtual.Recordset!codigo
lblLabels(1).Visible = False
dcLojas.Visible = False
fraData.Top = 120
fraData.Left = 4680
fraData.Height = 680
fraData.Width = 3955


adoConsultas.RecordSource = "SELECT Descricao FROM Tabeladepreco WHERE Loja=" & RetornaCodigoLojaMatriz
adoConsultas.Refresh
cbPrecos.Clear
If adoConsultas.Recordset.RecordCount > 0 Then
    adoConsultas.Recordset.MoveFirst
    While Not adoConsultas.Recordset.EOF
        cbPrecos.AddItem IIf(IsNull(adoConsultas.Recordset!descricao), "", adoConsultas.Recordset!descricao)
        adoConsultas.Recordset.MoveNext
    Wend
End If

Fabricantes.RecordSource = "SELECT * FROM fabricante WHERE nome IS NOT NULL AND nome <> '' AND loja=" & RetornaCodigoLojaMatriz
Fabricantes.Refresh

fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE nome IS NOT NULL AND nome <> '' AND LOJA=" & RetornaCodigoLojaMatriz
fornecedor.Refresh

paramentros.Refresh

If tipo = "POSESTOQUE" Then
        Visao.ReportFileName = "saldoestoque.rpt"
        Me.Caption = "Relatorio de Posicao de Estoque"
        fraData.Visible = False
        fraFornecedor.Width = 7815
        fraPrecos.Visible = True
        DataCombo2.Width = 6135
        frameSituacaoEstoque.Visible = True
ElseIf tipo = "PLANILHA_COLETAGEM" Then
        Visao.ReportFileName = "PLANILHA_COLETAGEM.rpt"
        Me.Caption = "Planilha de Coletagem de Estoque"
        fraData.Visible = False
        fraFornecedor.Width = 7815
        fraPrecos.Visible = True
        DataCombo2.Width = 6135
        frameSituacaoEstoque.Visible = True
        
ElseIf tipo = "MuiltiFilial_saldoestoque" Then

        Visao.ReportFileName = "MuiltiFilial_saldoestoque.rpt"
        Me.Caption = "Relatorio de Posicao de Estoque - Multi-Filial"
        fraData.Visible = False
        fraFornecedor.Width = 7815
        fraPrecos.Visible = True
        DataCombo2.Width = 6135

ElseIf tipo = "Vemdas_Geral" Then
        Visao.ReportFileName = "DemonstrativoDeVendasECusto.rpt"
        Me.Caption = "Demostrativo Geral de Vendas"
        fraPrecos.Visible = True
        fraFornecedor.Visible = False
        DataCombo2 = "TODOS"
        CODFORN = 0
ElseIf tipo = "Vemdas_Fornecedor" Then
        fraPrecos.Visible = True
        Me.Caption = "Demostrativo Geral de Vendas"
        Visao.ReportFileName = "DemonstrativoDeVendasECustoPorFornecedor.rpt"
        Me.Caption = "Demostrativo de Vendas por Fornecedor"
ElseIf tipo = "MOVIESTOQUE" Then
        Visao.ReportFileName = "MovEstoque.rpt"
        Me.Caption = "Relatorio de Movimentação de Estoque"
        Check1.Visible = True
ElseIf tipo = "ENTRADASAIDA" Then
        Visao.ReportFileName = "RelEstoqueES.rpt"
        Me.Caption = "Relatorio de Entradas e Saídas no Estoque"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
ElseIf tipo = "SEMMOVIMENTO" Then
        Visao.ReportFileName = "ProdSemMovimento.rpt"
        Me.Caption = "Relatorio de Produtos sem Rotatividade de Vendas"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
        fraData.Caption = "Período"
ElseIf tipo = "SEMTRANSFERENCIA" Then
        Visao.ReportFileName = "ProdSemTransferencia.rpt"
        Me.Caption = "Relatorio de Produtos sem Transferências"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
        fraData.Caption = "Período"
ElseIf tipo = "TRANSFERENCIAS" Or tipo = "TRANSF_POR_PRODUTO" Or tipo = "ESTOQUEPORFILIALENT" Or tipo = "ESTOQUEPORFILIALSAI" Then
        If tipo = "ESTOQUEPORFILIALENT" Or tipo = "ESTOQUEPORFILIALSAI" Then
           If tipo = "ESTOQUEPORFILIALENT" Then
              Me.Caption = "Relatorio de Estoque por Filial - ENTRADAS/SALDO"
           Else
              Me.Caption = "Relatorio de Estoque por Filial - SAIDAS/SALDO"
           End If
           lblLabels(1) = "Centro Adm."
           adoLojas.RecordSource = "select * from CentroAdministrativo"
           adoLojas.Refresh
           dcLojas.ListField = "NomeCentroAdm"
           dcLojas.BoundColumn = "CodigoCentroADM"
           Me.Height = 3150
           Frame3.Top = 1400
           fraProdutos.Visible = False
            Frame1.Visible = False
           fraFornecedor.Visible = False
           
        Else
           Me.Caption = "Relatorio de Transferências entre Lojas"
        End If
        Check1.Visible = True
        adoLojas.Refresh
        If tipo = "TRANSF_POR_PRODUTO" Then
           Check1.Visible = True
        Else
           Check1.Caption = "Relatório Detalhado"
        End If
        fraData.Visible = True
        lblLabels(1).Visible = True
        dcLojas.Visible = True
        fraData.Top = 0
        fraData.Left = 4688
        fraData.Height = 975
        fraData.Width = 3500
ElseIf tipo = "SEMCOMPRA" Then
        Visao.ReportFileName = "ProdSemCompra.rpt"
        Me.Caption = "Relatorio de Produtos sem compras recentes"
        Check1.Visible = True
        Check1.Caption = "Incluir Produtos sem Estoque"
        fraData.Caption = "Período"
End If


Grupo.RecordSource = "SELECT * FROM GRUPO WHERE DESCRICAO IS NOT NULL AND DESCRICAO <> '' AND LOJA=" & RetornaCodigoLojaMatriz
Grupo.Refresh

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()

If tipo = "MOVIESTOQUE" Or tipo = "ENTRADASAIDA" Or tipo = "TRANSFERENCIAS" Or SEMMOVIMENTO Then
    nRet = VerificaAcesso("RelMovEst")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
End If

 

AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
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
   chkGeral.Value = 0
   If Len(Trim(Text1)) = 0 Or Trim(Text1) = "TODOS" Then
      Text1 = "TODOS"
      CODGRUPO.SetFocus
      Exit Sub
   End If
   PRODUTOS.Refresh
   
   Set pProduto = FuncoesExtras_LocalizarProdutoRapida(RetornaCodigoLojaMatriz, 0, Text1, 0, True)
   
   If pProduto.CP_Codigo = 0 Then
      MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
      Text1 = ""
      Exit Sub
   Else
       GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE itensgradeproduto.chaveunica =" & pProduto.IG_ChaveUnica
       GRADEPRODUTOS.Refresh
   End If

     If GRADEPRODUTOS.Recordset.RecordCount > 0 Then
        PRODUTOS.RecordSource = "select * from cadproduto where chaveunica=" & Val(GRADEPRODUTOS.Recordset!codigo) & " and loja=" & RetornaCodigoLojaMatriz
        PRODUTOS.Refresh
        codproduto = GRADEPRODUTOS.Recordset!CHAVEUNICA
        If GRADEPRODUTOS.Recordset.RecordCount = 1 Then
           Text1 = PRODUTOS.Recordset!codigo & " - " & PRODUTOS.Recordset!Nome & "  " & IIf(IsNull(GRADEPRODUTOS.Recordset!COR), "", GRADEPRODUTOS.Recordset!COR) & "  " & IIf(IsNull(GRADEPRODUTOS.Recordset!Tamanho), "", GRADEPRODUTOS.Recordset!Tamanho)
           Command1.SetFocus
        End If
     Else
        PRODUTOS.RecordSource = "select * from cadproduto where codigo=" & pProduto.CP_Codigo & " and loja=" & RetornaCodigoLojaMatriz
        PRODUTOS.Refresh
        If PRODUTOS.Recordset.RecordCount = 0 Then
            MsgBox "Não achou o produto"
            Text1 = ""
            Exit Sub
        Else
           PRODUTOS.Recordset.MoveFirst
           codproduto = PRODUTOS.Recordset!codigo
           Text1 = PRODUTOS.Recordset!codigo & " - " & PRODUTOS.Recordset!Nome & " << GERAL >> "
           Command1.SetFocus
        End If
     End If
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


