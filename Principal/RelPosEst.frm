VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form TransPorPeriodo 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Transferência de mercadoria por Período/Loja"
   ClientHeight    =   2160
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6345
   Icon            =   "RelPosEst.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2160
   ScaleWidth      =   6345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton Command1 
      Caption         =   "Relatorio de Tansf."
      Height          =   300
      Left            =   4350
      TabIndex        =   4
      Top             =   165
      Width           =   1785
   End
   Begin VB.CommandButton cmdTransf 
      Caption         =   "Gerar Transf."
      Height          =   300
      Left            =   4320
      TabIndex        =   5
      Top             =   690
      Width           =   1785
   End
   Begin VB.CommandButton cmdGerarEtiqueta 
      Caption         =   "Gerar Etiquetas"
      Height          =   300
      Left            =   3015
      TabIndex        =   6
      Top             =   1605
      Width           =   1785
   End
   Begin VB.Frame fraData 
      BackColor       =   &H00DDECEE&
      Caption         =   "Período"
      Height          =   1035
      Left            =   285
      TabIndex        =   10
      Top             =   60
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
         Bindings        =   "RelPosEst.frx":1CFA
         Height          =   315
         Left            =   825
         TabIndex        =   3
         Top             =   555
         Width           =   2610
         _ExtentX        =   4604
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
         Left            =   75
         TabIndex        =   14
         Top             =   600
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
         TabIndex        =   12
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
         TabIndex        =   11
         Top             =   255
         Width           =   360
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDECEE&
      Height          =   975
      Left            =   240
      TabIndex        =   8
      Top             =   1110
      Width           =   5970
      Begin VB.ComboBox Combo1 
         Height          =   315
         ItemData        =   "RelPosEst.frx":1D11
         Left            =   105
         List            =   "RelPosEst.frx":1D24
         TabIndex        =   15
         Text            =   "1º-(1x1 - 4 cm)"
         Top             =   480
         Width           =   2640
      End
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
         Left            =   4800
         Picture         =   "RelPosEst.frx":1D83
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Modelos de Etiquetas:"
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
         Left            =   105
         TabIndex        =   16
         Top             =   240
         Width           =   1905
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   30
         TabIndex        =   9
         Top             =   105
         Width           =   5880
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
   Begin MSAdodcLib.Adodc Data1 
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
      TabIndex        =   13
      Text            =   "Text2"
      Top             =   4365
      Visible         =   0   'False
      Width           =   930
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   3135
      Top             =   1290
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
End
Attribute VB_Name = "TransPorPeriodo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public caminhodestino As String
Public tipo As String

Private Sub cbPrecos_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
    If KeyAscii = 13 Then
        If Len(Trim(cbPrecos.text)) > 0 Then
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
    If Len(Trim(cbPrecos.text)) = 0 Then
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

Private Sub cmdGerarEtiqueta_Click()
If Not Valida() Then Exit Sub
Me.enabled = False
cmdGerarEtiqueta.enabled = False

If GerarEtiquetas(datai, dataf, IIf(Not IsNumeric(dcLojas.BoundText), 0, dcLojas.BoundText)) Then
    MsgBox "Todas as etiquetas foram impressas com SUCESSO!!!", vbInformation, "Transferencia"
End If

Me.enabled = True
cmdGerarEtiqueta.enabled = True


End Sub

Private Sub cmdTransf_Click()
If Not Valida() Then Exit Sub
Me.enabled = False
cmdTransf.enabled = False

If TransferirArquivos(datai, dataf, IIf(Not IsNumeric(dcLojas.BoundText), 0, dcLojas.BoundText)) Then
    MsgBox "Todos os Arquivos foram Copiados com SUCESSO!!!", vbInformation, "Transferencia"
End If

Me.enabled = True
cmdTransf.enabled = True

End Sub
Function Valida() As Boolean
On Error GoTo skjdskj
If Not IsDate(datai) Or Not IsDate(dataf) Then
   MsgBox "Data inválida !!!", vbInformation, Me.Caption
   Exit Function
End If

If Not IsNumeric(dcLojas.BoundText) And dcLojas <> "TODAS" Then
   MsgBox "Informe uma loja !!!!", vbInformation, Me.Caption
   Exit Function
End If

Valida = True

Exit Function
skjdskj:
MsgBox Err.Description
End Function
Private Sub Command1_Click()
On Error GoTo dfkjgfkj
If Not Valida() Then Exit Sub
 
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


 
LogarRelatorio visao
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
    !datai = IIf(IsDate(datai), datai, Date)
    !dataf = IIf(IsDate(dataf), dataf, Date)
    .Update
End With
 
 


visao.SelectionFormula = "{DadosTransf.data}>=#" & Format(datai, "mm/dd/yy") & "# and {DadosTransf.data}<=#" & Format(dataf, "mm/dd/yy") & "#" & IIf(dcLojas <> "TODAS", " AND {DadosTransf.lojadestino}=" & dcLojas.BoundText, "") & " and {dadostransf.loja}=" & Form1.lojaAtual.Recordset!codigo


visao.ReportFileName = "RelDetalhesTransfLoja.rpt"

nIndice = visao.RetrieveLogonInfo
For i = 0 To nIndice - 1
    visao.LogOnInfo(i) = "dsn=" & Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo")) & _
                                  ";dsq=" & Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco")) & _
                                  ";uid=" & Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login")) & ";"
                                  
Next

'cnConexaoUniversal.BeginTrans
 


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
    dataf.SelStart = 0
    dataf.SelLength = Len(dataf)
End If
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
End Sub

Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Command1.SetFocus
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
        SendKeys "{tab}"
    End If
    KeyAscii = 0
End Sub

Private Sub dcLojas_LostFocus()
    If fraData.Visible = True Then
        If Len(Trim(dcLojas.text)) <= 0 Then
            dcLojas.text = "TODAS"
        End If
    End If
End Sub


Private Sub dataf_LostFocus()
If fraData.Visible = True Then
    If Not IsDate(dataf) And Len(Trim(dataf)) > 0 Then
        MsgBox "Digite um data valida"
    End If
End If
End Sub

Private Sub datai_GotFocus()
If fraData.Visible = True Then
    datai.SelStart = 0
    datai.SelLength = Len(datai)
End If
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dataf.SetFocus
End If
End Sub

Private Sub datai_LostFocus()
If fraData.Visible = True Then
    If Not IsDate(datai) And Len(Trim(datai)) > 0 Then
        MsgBox "Digite um data valida"
    End If
End If
End Sub

Private Sub Form_Activate()
On Error GoTo djkdfkj
'-Define_DataCombo_Filial Me, Form1.lojaAtual.Recordset!Codigo

paramentros.Refresh
           
adoLojas.RecordSource = "select * from Lojas"
adoLojas.Refresh
dcLojas.ListField = "Nome"
dcLojas.BoundColumn = "Codigo"

adoLojas.Refresh


Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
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




Function TransferirArquivos(dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As Boolean
On Error GoTo sdkjsdkjsk
     Dim cTitulo As String
     cTitulo = Me.Caption
     
     Dim dadostransconsulta As New ADODB.Recordset
     
     faznoInicio = 1
     cCaminhoOriginal = CurDir
     SalvarArqMov.vFormulario = Me.name
     SalvarArqMov.Show 1
     Caminho = cCaminhoOriginal
     Transferencia.Caminho = Caminho
     Transferencia.caminhodestino = caminhodestino
     
     If Len(Trim(caminhodestino)) = 0 Then
        MsgBox "O RE-ENVIO NÃO FOI REALIZADO" & vbCrLf & vbCrLf & vbCrLf & "SELECIONE UM CAMINHO VALIDO!!!", vbInformation, "Falha na Transferencia"
        Exit Function
     End If
     
     
     
     
     Set dadostransconsulta = cnConexaoUniversal.Execute("select * from dadostransf where data >='" & Format(dDataInicial, "mm/dd/yy") & "' and data<='" & Format(dDataFinal, "mm/dd/yy") & IIf(nLoja = 0, "", "' and lojadestino=" & nLoja))
     With dadostransconsulta
          If .RecordCount > 0 Then
             .MoveFirst
             DoEvents
             
             While Not .EOF
                 Dim vrArquivos As Variant
                 'ConsultaTransferencia (dadostransconsulta.Recordset!Codigo)
                 'consulta a transferencia
                 Transferencia.datPrimaryRs.RecordSource = "select * from dadostransf where codigo=" & !codigo
                 Transferencia.datPrimaryRs.Refresh
                 Me.Caption = "Aguarde....copiando transferência " & !codigo
                 
                 cNomeArquivos = Transferencia.GeracaoDosArquivosDaTransferencia(!codigo)
                 Transferencia.CopiaDosArquivosDaTransferencia (cNomeArquivos)
                 'Verificando arquivos copiados
                 bRetornoVerificacao = Transferencia.VerificaArquivosNoDestino(cNomeArquivos, !codigo)
                 Transferencia.datPrimaryRs.RecordSource = "select * from dadostransf where codigo IS NULL"
                 Transferencia.datPrimaryRs.Refresh
                
                 Transferencia.Data1.RecordSource = "SELECT * FROM ItensMovTrans WHERE 1>2"
                 Transferencia.Data1.Refresh
                 If Not bRetornoVerificacao(0) Or Len(Trim(bRetornoVerificacao(1))) = 0 Then 'FALHA NA COPIA DOS ARQUIVOS
                    MsgBox "Os arquivos gerados ESTÃO CORROMPIDOS." & String(3, vbCrLf) & "Isso geralmente ocorre por falha no dispositivo <<Destino>> " & String(2, vbCrLf) & UCase("Substitua o mesmo e Repita o procedimento.") & String(2, vbCrLf) & "Favor RE-ENVIAR or arquivos !!!!", vbExclamation
                    Me.enabled = True
                    Exit Function
                 End If
             
                cNomeArquivoMestreCRCTrans = bRetornoVerificacao(1)
             
                'copia arquivo mestre crc
                FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoMestreCRCTrans, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoMestreCRCTrans
             
                'exclui arquivos mestre
                Kill Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoMestreCRCTrans
                'exclui arquivos de dados
                Transferencia.ExcluirArquivoDados (cNomeArquivos)
                .MoveNext
            Wend
        Else
            Exit Function
        End If
    End With
    Me.Caption = cTitulo

    
TransferirArquivos = True
Exit Function
Me.Caption = cTitulo
sdkjsdkjsk:
MsgBox Err.Description

End Function
Function GerarEtiquetas(dDataInicial As Date, dDataFinal As Date, nLoja As Integer)
On Error GoTo teste
Dim dadostransconsulta  As New ADODB.Recordset
Dim clRetorno As New Collection
Dim cTitulo As String
cTitulo = Me.Caption
     
     
Set dadostransconsulta = cnConexaoUniversal.Execute("select * from dadostransf where data >='" & Format(dDataInicial, "mm/dd/yy") & "' and data<='" & Format(dDataFinal, "mm/dd/yy") & IIf(nLoja = 0, "", "' and lojadestino=" & nLoja))
 
With dadostransconsulta
        If .RecordCount = 0 Then Exit Function
    Dim cListaTrans As String
    While Not .EOF
            Me.Caption = "Aguarde....gerando etiquetas da transferência " & !codigo
            Transferencia.datPrimaryRs.RecordSource = "select * from dadostransf where codigo=" & !codigo
            Transferencia.datPrimaryRs.Refresh
            
            Transferencia.dadosetiqueta.Refresh
            With Transferencia.dadosetiqueta.Recordset
                 .AddNew
                 !Data = Date
                 .Update
                 nCodigoChaveUnica = !Id
            End With
            
            cListaTrans = cListaTrans & "{codigobarra.sequencia}=" & nCodigoChaveUnica & " or"
            
            Transferencia.tabetiqueta.RecordSource = "select * from codigobarra where sequencia = " & nCodigoChaveUnica
            Transferencia.tabetiqueta.Refresh
            
            Transferencia.Data1.RecordSource = "select * from itensmovtrans where codigo=" & !codigo
             
            With Transferencia.Data1.Recordset
                
                 
                 
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                             nQtEtiqueta = !quantidade
                             
                             Transferencia.produtos.RecordSource = "select itensgradeproduto.codbarraint from cadproduto inner join itensgradeproduto  on itensgradeproduto.codigo=cadproduto.chaveunica where itensgradeproduto.chaveunica=" & Transferencia.Data1.Recordset!codprod
                             Transferencia.produtos.Refresh
                             
                             Set clRetorno = RetornaMensagemLoja2(Transferencia.datPrimaryRs.Recordset!LojaDestino)
                             
                             'vrDadosLoja = Split(Trim(RetornaMensagemLoja(Transferencia.datPrimaryrs.Recordset!LojaDestino)), "|")
                             If clRetorno.Count > 0 Then
                                cMensagem = clRetorno("Mensagem")
                                 cNomeLoja = clRetorno("Loja")
                             End If
                             While nQtEtiqueta > 0
                                  With Transferencia.tabetiqueta.Recordset
                                      
                                      If Transferencia.produtos.Recordset.RecordCount > 0 Then
                             
                                         'If ItensGrade.Recordset.RecordCount > 0 Then
                                            Transferencia.Barcod1.Caption = Trim(Transferencia.produtos.Recordset!codbarraint)
                                            .AddNew
                                            !sequencia = nCodigoChaveUnica
                                            !codigo = Transferencia.Data1.Recordset!codigopai
                                            !descricao = Transferencia.Data1.Recordset!descricao
                                            !tam = Transferencia.Data1.Recordset!codtam
                                            !COR = Transferencia.Data1.Recordset!codcor
                                            !Preco = Transferencia.Data1.Recordset!Preco
                                            !msg1 = cNomeLoja
                                            !msg2 = cMensagem
                                            !codbarra = Trim(Transferencia.produtos.Recordset!codbarraint)
                                            
                                            
                                            Transferencia.TransfereParaControlePicture
                                            FileToBlob !imagem, App.Path & "\SavedBarcode.bmp"
                                       
                                            
                                            .Update
                                         'End If
                                      End If
                                  End With
                                  nQtEtiqueta = nQtEtiqueta - 1
                             Wend
                            .MoveNext
                    Wend
                 End If
            End With
            
            
       .MoveNext
    Wend
    Me.Caption = cTitulo
    
    
    
    CrystalReport1.WindowState = crptMaximized
    CrystalReport1.WindowShowPrintSetupBtn = True
    'ret = CrystalReport1.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    CrystalReport1.WindowState = crptMaximized
    If Combo1 = "1º-(1x1 - 4 cm)" Then
    CrystalReport1.ReportFileName = "etiqueta01.rpt"
    ElseIf Combo1 = "2º-(10 x 3 10 cm)" Then
    CrystalReport1.ReportFileName = "etiqueta02.rpt"
    ElseIf Combo1 = "3º-(1 x 2 6 cm)" Then
    CrystalReport1.ReportFileName = "etiqueta03.rpt"
    ElseIf Combo1 = "4º-(5 x 8 10 cm)" Then
    CrystalReport1.ReportFileName = "etiqueta04.rpt"
    End If
    nIndice = CrystalReport1.RetrieveLogonInfo
    
    For i = 0 To nIndice - 1
        CrystalReport1.LogOnInfo(i) = "dsn=" & Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo")) & _
                                      ";dsq=" & Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco")) & _
                                      ";uid=" & Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login")) & ";"
                                      
    Next
    LogarRelatorio CrystalReport1

    CrystalReport1.SelectionFormula = Left(cListaTrans, Len(cListaTrans) - 3)
    CrystalReport1.RetrieveDataFiles
    CrystalReport1.Action = 1
     
    cnConexaoUniversal.Execute "delete from codigobarra where " & Replace(Replace(CrystalReport1.SelectionFormula, "{", " "), "}", " ")
 
    
End With

Exit Function
teste:
MsgBox Err.Description
Resume Next
End Function
