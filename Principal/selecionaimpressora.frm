VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form SeleImpressora 
   BackColor       =   &H00D7EBF0&
   Caption         =   "Configurações Básicas do Sistema"
   ClientHeight    =   3870
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8685
   Icon            =   "selecionaimpressora.frx":0000
   LinkTopic       =   "Form4"
   ScaleHeight     =   3870
   ScaleWidth      =   8685
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.ComboBox cbLoja 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1680
      TabIndex        =   27
      Top             =   3262
      Width           =   3975
   End
   Begin MSComDlg.CommonDialog cdImpressorar 
      Left            =   7920
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cance&lar"
      Height          =   375
      Left            =   7200
      TabIndex        =   17
      Top             =   3240
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Concluir"
      Height          =   375
      Left            =   5760
      TabIndex        =   16
      Top             =   3240
      Width           =   1215
   End
   Begin VB.CommandButton btCaptura 
      Caption         =   "Capturar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   4
      Left            =   7560
      TabIndex        =   15
      Top             =   2632
      Width           =   945
   End
   Begin VB.CommandButton btCaptura 
      Caption         =   "Capturar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   3
      Left            =   7560
      TabIndex        =   14
      Top             =   2152
      Width           =   945
   End
   Begin VB.CommandButton btCaptura 
      Caption         =   "Capturar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   2
      Left            =   7560
      TabIndex        =   13
      Top             =   1672
      Width           =   945
   End
   Begin VB.CommandButton btCaptura 
      Caption         =   "Capturar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   1
      Left            =   7560
      TabIndex        =   12
      Top             =   1192
      Width           =   945
   End
   Begin VB.TextBox Porta 
      Height          =   285
      Index           =   4
      Left            =   5040
      TabIndex        =   10
      Top             =   2640
      Width           =   2370
   End
   Begin VB.TextBox Porta 
      Height          =   285
      Index           =   3
      Left            =   5040
      TabIndex        =   9
      Top             =   2160
      Width           =   2370
   End
   Begin VB.TextBox Porta 
      Height          =   285
      Index           =   2
      Left            =   5040
      TabIndex        =   8
      Top             =   1680
      Width           =   2370
   End
   Begin VB.TextBox Porta 
      Height          =   285
      Index           =   1
      Left            =   5040
      TabIndex        =   7
      Top             =   1200
      Width           =   2370
   End
   Begin VB.TextBox Porta 
      Height          =   285
      Index           =   0
      Left            =   5040
      TabIndex        =   6
      Top             =   720
      Width           =   2370
   End
   Begin VB.TextBox Nome 
      Height          =   285
      Index           =   4
      Left            =   2520
      TabIndex        =   5
      Top             =   2618
      Width           =   2370
   End
   Begin VB.TextBox Nome 
      Height          =   285
      Index           =   3
      Left            =   2520
      TabIndex        =   4
      Top             =   2138
      Width           =   2370
   End
   Begin VB.TextBox Nome 
      Height          =   285
      Index           =   2
      Left            =   2520
      TabIndex        =   3
      Top             =   1658
      Width           =   2370
   End
   Begin VB.TextBox Nome 
      Height          =   285
      Index           =   1
      Left            =   2520
      TabIndex        =   2
      Top             =   1178
      Width           =   2370
   End
   Begin VB.CommandButton btCaptura 
      Caption         =   "Capturar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   0
      Left            =   7560
      TabIndex        =   11
      Top             =   712
      Width           =   945
   End
   Begin VB.TextBox Nome 
      Height          =   285
      Index           =   0
      Left            =   2520
      TabIndex        =   1
      Top             =   698
      Width           =   2370
   End
   Begin MSAdodcLib.Adodc adoLoja 
      Height          =   330
      Left            =   7560
      Top             =   120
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
      RecordSource    =   "select * from lojas"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackColor       =   &H00D7EBF0&
      BackStyle       =   0  'Transparent
      Caption         =   "Loja Padrão:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   26
      Top             =   3307
      Width           =   1350
   End
   Begin VB.Label Label9 
      BackColor       =   &H00C4D7DF&
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   120
      TabIndex        =   25
      Top             =   3120
      Width           =   8415
   End
   Begin VB.Label Label8 
      BackColor       =   &H00C4D7DF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Porta:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5040
      TabIndex        =   24
      Top             =   240
      Width           =   2370
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C4D7DF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Impressora:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2520
      TabIndex        =   23
      Top             =   240
      Width           =   2370
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackColor       =   &H00D7EBF0&
      BackStyle       =   0  'Transparent
      Caption         =   "Relatórios de Caixa:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   22
      Top             =   2640
      Width           =   2130
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackColor       =   &H00D7EBF0&
      BackStyle       =   0  'Transparent
      Caption         =   "Comprovantes:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   21
      Top             =   2160
      Width           =   1575
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackColor       =   &H00D7EBF0&
      BackStyle       =   0  'Transparent
      Caption         =   "Carnê:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   20
      Top             =   1680
      Width           =   690
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00D7EBF0&
      BackStyle       =   0  'Transparent
      Caption         =   "Orçamento:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   19
      Top             =   1200
      Width           =   1200
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00D7EBF0&
      BackStyle       =   0  'Transparent
      Caption         =   "Cotação:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   18
      Top             =   720
      Width           =   945
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C4D7DF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Módulos:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2010
   End
End
Attribute VB_Name = "SeleImpressora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public InicioSistema As Boolean

Private Sub Command1_Click()
On Error GoTo sksdkjsdkj

    Dim vArr As Variant
    
    If Len(Trim(cbLoja.Text)) <= 0 Then
        MsgBox "Énescessárioescolher uma loja padrão.", vbInformation, "DinnamuS"
        cbLoja.SetFocus
        Exit Sub
    End If
    vArr = Split(cbLoja.Text, " - ")

    'GeraArquivoDeConfigureacao Porta(0).Text, Porta(1).Text, Porta(2).Text, Porta(3).Text, Porta(4).Text, CStr(vArr(0))
    
    Unload Me

Exit Sub
sksdkjsdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
    End
End Sub

Private Sub Form_Activate()
On Error GoTo sksdkjsdkj

adoLoja.Refresh
With adoLoja.Recordset
    .MoveFirst
    While Not .EOF
        cbLoja.AddItem !Codigo & " - " & IIf(IsNull(!Nome) Or Len(Trim(!Nome)) <= 0, "", !Nome)
        .MoveNext
    Wend
End With

Exit Sub
sksdkjsdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btCaptura_Click(Index As Integer)
On Error GoTo Erro
    
    If Index = 0 Then
        cdImpressorar.ShowPrinter
        Nome(0).Text = Printer.DeviceName
        Porta(0).Text = Printer.port
    ElseIf Index = 1 Then
        cdImpressorar.ShowPrinter
        Nome(1).Text = Printer.DeviceName
        Porta(1).Text = Printer.port
    ElseIf Index = 2 Then
        cdImpressorar.ShowPrinter
        Nome(2).Text = Printer.DeviceName
        Porta(2).Text = Printer.port
    ElseIf Index = 3 Then
        cdImpressorar.ShowPrinter
        Nome(3).Text = Printer.DeviceName
        Porta(3).Text = Printer.port
    ElseIf Index = 4 Then
        cdImpressorar.ShowPrinter
        Nome(4).Text = Printer.DeviceName
        Porta(4).Text = Printer.port
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Erro
    If InicioSistema = True Then
        'Menu.FormAberto = True
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
