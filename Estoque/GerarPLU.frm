VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form GerarPLU 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Geração de PLU - Balança"
   ClientHeight    =   4545
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7920
   Icon            =   "GerarPLU.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4545
   ScaleWidth      =   7920
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame4 
      BackColor       =   &H00DBEDF2&
      Height          =   675
      Left            =   120
      TabIndex        =   16
      Top             =   2040
      Width           =   7725
      Begin VB.TextBox txDepartamento 
         Height          =   285
         Left            =   1440
         TabIndex        =   17
         Text            =   "GERAL"
         Top             =   240
         Width           =   6135
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Departamento:"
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
         Index           =   2
         Left            =   120
         TabIndex        =   18
         Top             =   285
         Width           =   1260
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DBEDF2&
      Height          =   675
      Left            =   120
      TabIndex        =   15
      Top             =   1320
      Width           =   7725
      Begin VB.TextBox CODGRUPO 
         Height          =   315
         Left            =   1035
         TabIndex        =   20
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox CODSUBGRUPO 
         Height          =   315
         Left            =   4725
         TabIndex        =   19
         Top             =   240
         Width           =   495
      End
      Begin MSDataListLib.DataCombo grupoatual 
         Bindings        =   "GerarPLU.frx":1CFA
         Height          =   315
         Left            =   1530
         TabIndex        =   21
         Top             =   240
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "GerarPLU.frx":1D0E
         Height          =   315
         Left            =   5235
         TabIndex        =   22
         Top             =   240
         Width           =   2350
         _ExtentX        =   4154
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
         Left            =   3720
         TabIndex        =   24
         Top             =   300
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
         TabIndex        =   23
         Top             =   300
         Width           =   585
      End
   End
   Begin VB.ComboBox cbNomeBalanca 
      Height          =   315
      ItemData        =   "GerarPLU.frx":1D25
      Left            =   4920
      List            =   "GerarPLU.frx":1D2F
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   180
      Width           =   2895
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Height          =   675
      Left            =   2280
      TabIndex        =   11
      Top             =   660
      Width           =   5565
      Begin VB.CommandButton btBuscar 
         BackColor       =   &H00DBEDF2&
         Caption         =   "Buscar"
         Height          =   300
         Left            =   4680
         TabIndex        =   25
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox CAMINHO 
         Height          =   285
         Left            =   2340
         TabIndex        =   3
         Text            =   "C:\"
         Top             =   240
         Width           =   2355
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Local p/ Geração da PLU"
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
         TabIndex        =   12
         Top             =   285
         Width           =   2205
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DBEDF2&
      Height          =   975
      Left            =   120
      TabIndex        =   6
      Top             =   3480
      Width           =   7725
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
         Picture         =   "GerarPLU.frx":1D45
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Gerar PLU"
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
         Picture         =   "GerarPLU.frx":2947
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   20
         TabIndex        =   7
         Top             =   120
         Width           =   7680
      End
   End
   Begin MSAdodcLib.Adodc MovEstoque 
      Height          =   330
      Left            =   600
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
      Left            =   240
      Top             =   4050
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
      Left            =   240
      Top             =   4050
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
      Left            =   480
      Top             =   4050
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
      Left            =   240
      Top             =   4050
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
      Left            =   240
      Top             =   4050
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
      Left            =   240
      Top             =   4050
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
      Height          =   285
      Left            =   480
      TabIndex        =   0
      Top             =   3630
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSAdodcLib.Adodc paramentros 
      Height          =   330
      Left            =   360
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
      Left            =   360
      TabIndex        =   9
      Text            =   "Text2"
      Top             =   3720
      Visible         =   0   'False
      Width           =   930
   End
   Begin VB.Frame fraPrecos 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Tabela de Preços"
      Height          =   675
      Left            =   105
      TabIndex        =   10
      Top             =   660
      Width           =   2055
      Begin VB.ComboBox cbPrecos 
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   1815
      End
   End
   Begin MSAdodcLib.Adodc adoConsultas 
      Height          =   330
      Left            =   240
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
   Begin MSComDlg.CommonDialog cdPastas 
      Left            =   120
      Top             =   3600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00DBEDF2&
      Caption         =   $"GerarPLU.frx":35DB
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   14
      Top             =   2880
      Width           =   7695
   End
   Begin VB.Label Label1 
      BackColor       =   &H00D8E1E7&
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Balança:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3240
      TabIndex        =   13
      Top             =   150
      Width           =   4575
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Opções da PLU"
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
      Left            =   135
      TabIndex        =   8
      Top             =   120
      Width           =   2655
   End
End
Attribute VB_Name = "GerarPLU"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public tipo As String
Public vLocalGravacao As String
Public vRetorno As Boolean

Private Sub btBuscar_Click()
On Error GoTo dkjfdkj
    
        
    vLocalGravacao = ""
    SalvarArq.vFormulario = Me.Name
    SalvarArq.Dir1.Path = "c:\"
    SalvarArq.Drive1.Drive = "C:\"
    vRetorno = True
    SalvarArq.Show 1
    If Len(Trim(vLocalGravacao)) > 0 Then
        Caminho.Text = vLocalGravacao
    Else
        Caminho.Text = "C:\"
    End If
    CODGRUPO.SetFocus

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CAMINHO_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    CODGRUPO.SetFocus
End If
End Sub

Private Sub Caminho_LostFocus()
If Len(Trim(Caminho)) > 3 Then
    If Right(Caminho, 1) <> "\" Then
        Caminho = Caminho & "\"
    End If
End If
End Sub

Private Sub cbNomeBalanca_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
    If KeyAscii = 13 Then
        If Len(Trim(cbNomeBalanca.Text)) > 0 Then
            cbPrecos.SetFocus
        Else
            cbNomeBalanca.SetFocus
        End If
    End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbPrecos_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
    If KeyAscii = 13 Then
        If Len(Trim(cbPrecos.Text)) > 0 Then
            Caminho.SetFocus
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
             txDepartamento.SetFocus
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
Dim vChaveSubGrupo As Integer

If Len(Trim(Caminho.Text)) > 3 And Right(Trim(Caminho.Text), 1) <> "\" Then
    Caminho = Caminho & "\"
End If

If Len(Trim(CODSUBGRUPO)) <= 0 Or Val(CODSUBGRUPO) = 0 Then
     vChaveSubGrupo = 0
Else
   With subgrupo.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("codigo='" & CODSUBGRUPO & "'")
        If .EOF Then
           vChaveSubGrupo = 0
        Else
          vChaveSubGrupo = !CHAVEUNICA
        End If
     End If
   End With
End If

Dim rstTmp As New ADODB.Recordset
GRADEPRODUTOS.RecordSource = "SELECT DISTINCT isnull(cadproduto.unidade,'UN') unidade, cadproduto.Codigo, isnull(cadproduto.REF,cadproduto.codigo) ref, isnull(cadproduto.NomeBalanca,cadproduto.nome) NomeBalanca, cadproduto.NOMEIMPRESSO, cadproduto.nome, Itenstabelapreco.PRECOVENDA, isnull(cadproduto.validade,0) validade " & _
                             "FROM cadproduto INNER JOIN itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                             "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN " & _
                             "Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                             IIf((Trim(grupoatual.Text)) <> "TODOS", " INNER JOIN grupo ON cadproduto.loja = grupo.loja AND cadproduto.grupo = grupo.Codigo", "") & _
                             IIf((Trim(DataCombo1.Text)) <> "TODOS", " INNER JOIN subgrupo ON cadproduto.idsubgrupo = subgrupo.chaveunica ", "") & _
                             " WHERE ISNULL(ATIVADO,0)=1 AND ISNULL(BLOQUEADO,0)=0 AND CADPRODUTO.LOJA=" & RetornaCodigoLojaMatriz & " AND CADPRODUTO.FRANCIONADO=1 AND TABELADEPRECO.DESCRICAO='" & cbPrecos & "'  AND cadproduto.feito = 1 " & _
                             IIf(Trim(grupoatual.Text) = "TODOS", "", " AND grupo.Codigo=" & CODGRUPO.Text) & _
                             IIf(Trim(DataCombo1.Text) = "TODOS", "", " AND subgrupo.chaveunica=" & vChaveSubGrupo) & _
                             "GROUP BY isnull(cadproduto.unidade,'UN'),cadproduto.Codigo, cadproduto.REF, cadproduto.NomeBalanca, cadproduto.NOMEIMPRESSO, cadproduto.nome, Itenstabelapreco.PRECOVENDA, cadproduto.validade"
GRADEPRODUTOS.Refresh
If cbNomeBalanca.Text = "TOLEDO" Then
    With GRADEPRODUTOS.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            Open Caminho & "TXITENS.TXT" For Output As #1
            While Not .EOF
                      If IsNull(!ref) Then
                         nCodigoProduto = !codigo
                      Else
                        nCodigoProduto = IIf(Len(Trim(CStr(!ref))) <= 0, "", Trim(CStr(!ref)))
                      End If
                      If IsNull(!NomeBalanca) = False Or Len(Trim(!NomeBalanca)) > 0 Then
                            cDescricao = Trim(!NomeBalanca)
                      Else
                            cDescricao = IIf(Len(Trim(!NOMEIMPRESSO)) > 0, UCase(Left(Trim(!NOMEIMPRESSO), 20)), UCase(Left(Trim(!Nome), 20)))
                      End If
                      If IsNull(!precovenda) Then
                        nPreco = 0
                      Else
                         nPreco = Replace(Replace(FormatarNumero(Trim(CStr(Round(!precovenda, 2)))), ",", ""), ".", "")
                      End If
                      Dim cCodigoProdutoPLU As String
                      Dim nTamCodigo As Integer
                      cValidade = Trim(CStr(IIf(IsNull(!validade), 0, !validade)))
                      nTamCodigo = IIf(IsNull(Form1.lojaAtual.Recordset!Balanca_qtdigitoscodigo), 6, Form1.lojaAtual.Recordset!Balanca_qtdigitoscodigo)
                      
                      If IIf(IsNull(Form1.lojaAtual.Recordset!Balanca_posicaozeros), "Esquerda", Form1.lojaAtual.Recordset!Balanca_posicaozeros) = "Esquerda" Then
                          cCodigoProdutoPLU = Padl(nCodigoProduto, nTamCodigo, "0")
                      Else
                          cCodigoProdutoPLU = Padr(nCodigoProduto, nTamCodigo, "0")
                      End If
                      
                      If Len(Trim(nCodigoProduto)) > 0 Then
                      
                        cLinha = "0101" & IIf(UCase(!Unidade) = "UN", "1", "0") & Padl(nCodigoProduto, 6, "0") & Padl(nPreco, 6, "0") & Padl(cValidade, 3, "0") & cDescricao
                    
                      End If
                      Print #1, cLinha
                      .MoveNext
            Wend
            Close #1
            MsgBox "O arquivo PLU <<" & Trim(Caminho) & "TXTITENS.TXT >> foi criado com sucesso !!!", vbExclamation
         Else
            MsgBox "NENHUM PRODUTO LOCALIZADO PARA OS CRITÉRIOS INFORMADOS", vbExclamation
         End If
    End With
ElseIf cbNomeBalanca.Text = "FILIZOLA" Then
    With GRADEPRODUTOS.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            Open Caminho & "CADTXT.TXT" For Output As #1
            While Not .EOF
                      If IsNull(!ref) Then
                         nCodigoProduto = !codigo
                      Else
                        nCodigoProduto = IIf(Len(Trim(CStr(!ref))) <= 0, "", Trim(CStr(!ref)))
                      End If
                      If IsNull(!NomeBalanca) = False Or Len(Trim(!NomeBalanca)) > 0 Then
                            cDescricao = Trim(!NomeBalanca)
                      Else
                            cDescricao = IIf(Len(Trim(!NOMEIMPRESSO)) > 0, UCase(Left(Trim(!NOMEIMPRESSO), 22)), UCase(Left(Trim(!Nome), 22)))
                      End If
                      If IsNull(!precovenda) Then
                        nPreco = 0
                      Else
                         nPreco = Replace(Replace(FormatarNumero(Trim(CStr(Round(!precovenda, 2)))), ",", ""), ".", "")
                      End If
                      cValidade = Trim(CStr(IIf(IsNull(!validade), 0, !validade)))
                      If Len(Trim(nCodigoProduto)) > 0 Then
                        cLinha = Padl(nCodigoProduto, 6, "0") & "p" & Padr(cDescricao, 22, " ") & Padl(nPreco, 7, "0") & Padl(cValidade, 3, "0")
                      End If
                      Print #1, cLinha
                      .MoveNext
            Wend
            Close #1
            Open Caminho & "SETORTXT.TXT" For Output As #1
            Dim vOrdenacao As Integer
            vOrdenacao = 0
            .MoveFirst
            While Not .EOF
                       If IsNull(!ref) Then
                         nCodigoProduto = !codigo
                      Else
                        nCodigoProduto = IIf(Len(Trim(CStr(!ref))) <= 0, "", Trim(CStr(!ref)))
                      End If
                      cDescricao = IIf(Len(Trim(CStr(txDepartamento.Text))) <= 0, "", Trim(CStr(txDepartamento.Text)))
                      cOrdenacao = CStr(vOrdenacao + 1)
                      If Len(Trim(nCodigoProduto)) > 0 Then
                        cLinha = Padr(cDescricao, 12, " ") & Padl(nCodigoProduto, 6, "0") & Padl(cOrdenacao, 4, "0") & "000"
                      End If
                      Print #1, cLinha
                      .MoveNext
            Wend
            Close #1
            MsgBox "Os arquivos PLUs <<" & Trim(Caminho) & "CADTXT.TXT e " & Trim(Caminho) & "SETORTXT.TXT>> forão criados com sucesso !!!", vbExclamation
         Else
            MsgBox "NENHUM PRODUTO LOCALIZADO PARA OS CRITÉRIOS INFORMADOS", vbExclamation
         End If
    End With
End If

Exit Sub
dfkjgfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
        txDepartamento.SetFocus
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
                  txDepartamento.SetFocus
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

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       If fraPrecos.Visible = False Then
            Command1.SetFocus
       Else
            cbPrecos.SetFocus
       End If
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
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
    Text1.SetFocus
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

If vRetorno = False Then
    vRetorno = True
        'nRet = VerificaAcesso(Me.Name)
        '        If nRet = 0 Then
        '            MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        '            Unload Me
        '            Exit Sub
        '        End If
    If tipo = "MOVIESTOQUE" Then
            nRet = VerificaAcesso("RelMovEst")
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
    End If
    
    adoConsultas.RecordSource = "SELECT Descricao FROM Tabeladepreco WHERE Loja=" & RetornaCodigoLojaMatriz
    adoConsultas.Refresh
    cbPrecos.Clear
    If adoConsultas.Recordset.RecordCount > 0 Then
        adoConsultas.Recordset.MoveFirst
        While Not adoConsultas.Recordset.EOF
            cbPrecos.AddItem adoConsultas.Recordset!descricao
            adoConsultas.Recordset.MoveNext
        Wend
    End If
    
    paramentros.Refresh
    Grupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & RetornaCodigoLojaMatriz
    Grupo.Refresh
    
    
    
    cbNomeBalanca.SetFocus

End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
vRetorno = False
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
   If Len(Trim(Text1)) = 0 Or Trim(Text1) = "TODOS" Then
      Text1 = "TODOS"
      CODGRUPO.SetFocus
      Exit Sub
   End If
   PRODUTOS.Refresh

                          If Trim(Text1) Like "*#*" And InStr(1, Text1, " ") = 0 Then
                                codproduto = 0
                                GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE REFERENCIA ='" & Text1 & "' AND loja=" & RetornaCodigoLojaMatriz
                                GRADEPRODUTOS.Refresh
                                If GRADEPRODUTOS.Recordset.RecordCount <= 0 Then
                                   If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                                      GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE CODBARRAINT ='" & Val(Text1) & "' AND loja=" & RetornaCodigoLojaMatriz
                                      GRADEPRODUTOS.Refresh
                                      If GRADEPRODUTOS.Recordset.RecordCount <= 0 Then
                                         If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                                            GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE CODBARRAFORN ='" & Text1 & "' AND loja=" & RetornaCodigoLojaMatriz
                                            GRADEPRODUTOS.Refresh
                                            If GRADEPRODUTOS.Recordset.RecordCount <= 0 Then
                                               If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                                                  If Len(Trim(Text1)) < 10 Then
                                                     PRODUTOS.RecordSource = "select * from cadproduto where loja=" & RetornaCodigoLojaMatriz & " and codigo=" & Val(Text1)  '& "'" ' and loja=" & RetornaCodigoLojaMatriz
                                                     PRODUTOS.Refresh
                                                     With PRODUTOS.Recordset
                                                         If .RecordCount = 0 Then
                                                            MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                            Text1 = ""
                                                            Exit Sub
                                                          End If
                                                          GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.CODIGO, itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto WHERE itensgradeproduto.codigo=" & PRODUTOS.Recordset!CHAVEUNICA & " AND itensgradeproduto.loja=" & RetornaCodigoLojaMatriz
                                                          GRADEPRODUTOS.Refresh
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
                            
                                 If GRADEPRODUTOS.Recordset.RecordCount > 0 Then
                                    PRODUTOS.RecordSource = "select * from cadproduto where chaveunica=" & Val(GRADEPRODUTOS.Recordset!codigo) & " and loja=" & RetornaCodigoLojaMatriz
                                    PRODUTOS.Refresh
                                    codproduto = GRADEPRODUTOS.Recordset!CHAVEUNICA
                                    Text1 = PRODUTOS.Recordset!codigo & " - " & PRODUTOS.Recordset!Nome & "  " & IIf(IsNull(GRADEPRODUTOS.Recordset!COR), "", GRADEPRODUTOS.Recordset!COR) & "  " & IIf(IsNull(GRADEPRODUTOS.Recordset!Tamanho), "", GRADEPRODUTOS.Recordset!Tamanho)
                                 Else
                                    PRODUTOS.RecordSource = "select * from cadproduto where codigo=" & Val(Text1) & " and loja=" & RetornaCodigoLojaMatriz
                                    PRODUTOS.Refresh
                                    If PRODUTOS.Recordset.RecordCount = 0 Then
                                        MsgBox "Não achou o produto"
                                        Text1 = ""
                                        Exit Sub
                                    Else
                                       PRODUTOS.Recordset.MoveFirst
                                       codproduto = PRODUTOS.Recordset!codigo
                                       Text1 = PRODUTOS.Recordset!codigo & " - " & PRODUTOS.Recordset!Nome & " << GERAL >> "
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

Private Sub txDepartamento_KeyPress(KeyAscii As Integer)
On Error GoTo rrrtkj
    
    If KeyAscii = 13 Then
        Command1.SetFocus
    End If

Exit Sub
rrrtkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txDepartamento_LostFocus()
On Error GoTo rrrtkj
    
    If Len(Trim(txDepartamento.Text)) <= 0 Then
        txDepartamento.Text = "GERAL"
    End If

Exit Sub
rrrtkj:
MsgBox Err.Description
Resume Next
End Sub
