VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form ConsultaGeralCaixa 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Automação DinnamuS - Resumo Geral de Caixa"
   ClientHeight    =   8310
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9750
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "ConsultaGeralCaixa.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8310
   ScaleWidth      =   9750
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CheckBox optImpressora 
      BackColor       =   &H00000000&
      Caption         =   "Papel A4."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   1
      Left            =   5520
      TabIndex        =   39
      Top             =   7800
      Width           =   2415
   End
   Begin VB.CheckBox optImpressora 
      BackColor       =   &H00000000&
      Caption         =   "Bobina (Mini-impressora)."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   0
      Left            =   5520
      TabIndex        =   38
      Top             =   7200
      Width           =   2775
   End
   Begin VB.OptionButton optTipoResumo 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Resumo por Operador de Caixa."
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
      Left            =   5280
      TabIndex        =   37
      Top             =   135
      Width           =   3135
   End
   Begin VB.OptionButton optTipoResumo 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Resumo por Caixa Cadastrado."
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
      Index           =   0
      Left            =   840
      TabIndex        =   36
      Top             =   135
      Value           =   -1  'True
      Width           =   3135
   End
   Begin VB.ListBox VentasGeral 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6570
      Left            =   120
      TabIndex        =   34
      Top             =   1635
      Visible         =   0   'False
      Width           =   5175
   End
   Begin DevPowerFlatBttn.FlatBttn fltCaixa 
      Height          =   285
      Left            =   120
      TabIndex        =   32
      Top             =   1350
      Width           =   2625
      _ExtentX        =   4630
      _ExtentY        =   503
      Style           =   1
      AutoSize        =   0   'False
      BackColor       =   12632256
      Caption         =   "Resumo do Caixa |F9|"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      TextColor       =   -2147483630
      Object.ToolTipText     =   ""
   End
   Begin VB.CommandButton btVoltarData 
      BackColor       =   &H00D8E1E7&
      Caption         =   "<"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   320
      Left            =   6945
      TabIndex        =   29
      Top             =   570
      Width           =   200
   End
   Begin VB.CommandButton btPassarData 
      BackColor       =   &H00D8E1E7&
      Caption         =   ">"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   320
      Left            =   8280
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   570
      Width           =   200
   End
   Begin VB.CommandButton btImprimir 
      BackColor       =   &H00D8E1E7&
      Caption         =   "&Imprimir - F8"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8415
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   7845
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00000000&
      Height          =   1935
      Left            =   5520
      TabIndex        =   19
      Top             =   3000
      Width           =   4095
      Begin VB.Label Label5 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Hora Fechamento:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   998
         Width           =   1575
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FECHAMENTO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   0
         TabIndex        =   26
         Top             =   120
         Width           =   4095
      End
      Begin VB.Label lbDiaFechamento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2280
         TabIndex        =   25
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fechamento Final:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   525
         Width           =   1695
      End
      Begin VB.Label Label13 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Operador:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   1478
         Width           =   1575
      End
      Begin VB.Label lbOperadorFechamento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1440
         TabIndex        =   22
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label lbHoraFechamento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2280
         TabIndex        =   21
         Top             =   960
         Width           =   1695
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      Height          =   1935
      Left            =   5520
      TabIndex        =   11
      Top             =   960
      Width           =   4095
      Begin VB.Label Label12 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Abertura inicial:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   998
         Width           =   1575
      End
      Begin VB.Label lbHoraAbertura 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2280
         TabIndex        =   17
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label lbOperadorAbertura 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1440
         TabIndex        =   16
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label Label10 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Operador:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   1478
         Width           =   1575
      End
      Begin VB.Label Label9 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "N° de Aberturas:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   518
         Width           =   1455
      End
      Begin VB.Label lbNumAbertura 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2280
         TabIndex        =   13
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "ABERTURA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   0
         TabIndex        =   12
         Top             =   120
         Width           =   4095
      End
   End
   Begin VB.ComboBox cbCaixas 
      Height          =   330
      Left            =   2400
      TabIndex        =   8
      Top             =   555
      Width           =   3495
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Height          =   1740
      Left            =   5520
      TabIndex        =   3
      Top             =   5040
      Width           =   4095
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "STATUS ATUAL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   0
         TabIndex        =   7
         Top             =   120
         Width           =   4095
      End
      Begin VB.Label lbStatus 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   480
         TabIndex        =   6
         Top             =   480
         Width           =   3015
      End
      Begin VB.Label lbTituloOperador 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "OPERADOR:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   480
         TabIndex        =   5
         Top             =   945
         Width           =   3015
      End
      Begin VB.Label lbOperador 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   480
         TabIndex        =   4
         Top             =   1305
         Width           =   3015
      End
   End
   Begin VB.ListBox SaldoCaixa 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6570
      Left            =   120
      TabIndex        =   2
      Top             =   1635
      Width           =   5175
   End
   Begin VB.CommandButton btExibir 
      BackColor       =   &H00D8E1E7&
      Caption         =   "Exibir"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   320
      Left            =   8600
      TabIndex        =   0
      Top             =   570
      Width           =   920
   End
   Begin MSMask.MaskEdBox mkData 
      Height          =   330
      Left            =   7110
      TabIndex        =   30
      Top             =   555
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin Crystal.CrystalReport ImpressaoA4 
      Left            =   0
      Top             =   5760
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "saldoestoque.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin DevPowerFlatBttn.FlatBttn fltVendedor 
      Height          =   285
      Left            =   2760
      TabIndex        =   33
      Top             =   1350
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   503
      Style           =   1
      AutoSize        =   0   'False
      BackColor       =   12632256
      Caption         =   "Resumo das Vendas |F10|"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      TextColor       =   -2147483630
      Object.ToolTipText     =   ""
   End
   Begin MSComDlg.CommonDialog impressora 
      Left            =   1815
      Top             =   5205
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      PrinterDefault  =   0   'False
   End
   Begin VB.Label Label7 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   300
      Left            =   120
      TabIndex        =   35
      Top             =   90
      Width           =   9495
   End
   Begin VB.Label lbProcesso 
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   120
      TabIndex        =   31
      Top             =   1080
      Width           =   5175
   End
   Begin VB.Image Image1 
      Height          =   1350
      Left            =   5520
      Picture         =   "ConsultaGeralCaixa.frx":1E5A
      Top             =   6840
      Width           =   4125
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Abertura de Caixa |F5|"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   240
      TabIndex        =   9
      Top             =   600
      Width           =   2115
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dia |F6| :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   6000
      TabIndex        =   1
      Top             =   600
      Width           =   810
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   480
      Left            =   120
      TabIndex        =   10
      Top             =   480
      Width           =   9495
   End
End
Attribute VB_Name = "ConsultaGeralCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Cod_Controle_Caixa As Currency
Private Cod_Controle_Caixa_Abertura As Currency
Private Cod_Controle_Caixa_Fechamento As Currency
Private vControleCXInicio As String
Private vControlesCXDia As String
Private vContr As Boolean
Private vControlesCXDiaCrystal As String
Private SALDOFINAL As Currency
Private SaldoCX As Currency
Private TOTALE As Currency
Private TOTALS As Currency
Private vContador As Integer
Private vContador2 As Integer
Private vDateCaixa As String
Private vControlesCX As New Collection
Private datPrimaryrs As ADODB.Recordset
Private DetalheFormas As ADODB.Recordset
Private Entrada As ADODB.Recordset
Private abrir As ADODB.Recordset
Private consulta As ADODB.Recordset
Private plano As ADODB.Recordset
Private Relatorio As ADODB.Recordset
Private ENTRADAS As ADODB.Recordset
Private SAIDAS As ADODB.Recordset



Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyF5 Then
        cbCaixas.SelLength = Len(cbCaixas.Text)
        cbCaixas.SetFocus
    ElseIf KeyCode = vbKeyF6 Then
        mkData.SelLength = Len(mkData.Text)
        mkData.SetFocus
    ElseIf KeyCode = vbKeyF7 Then
        btExibir_Click
        btImprimir_Click
    ElseIf KeyCode = vbKeyF8 Then
        btImprimir_Click
    ElseIf KeyCode = vbKeyF9 Then
        If fltVendedor.Checked = True Then
            fltVendedor.Checked = False
            SaldoCaixa.Visible = True
            VentasGeral.Visible = False
        Else
            fltCaixa.Checked = True
            SaldoCaixa.Visible = True
            VentasGeral.Visible = False
        End If
    ElseIf KeyCode = vbKeyF10 Then
        If fltCaixa.Checked = True Then
            fltCaixa.Checked = False
            SaldoCaixa.Visible = False
            VentasGeral.Visible = True
        Else
            fltVendedor.Checked = True
            SaldoCaixa.Visible = False
            VentasGeral.Visible = True
        End If
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    
    
    If cCodCaixa = "" Then
       MsgBox "O resumo de caixa não pode ser aberto por uma pessoa não autorizada.", vbInformation, "Consulta de Caixa"
       Unload Me
       Exit Sub
    Else
        mkData.Text = Date
    End If
    
    If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
        If Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Bobina (Mini-Impressora)" Then
            optImpressora(0).Value = 1
            optImpressora(1).Value = 0
        ElseIf Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Papel A4" Then
            optImpressora(0).Value = 0
            optImpressora(1).Value = 1
        Else
            optImpressora(0).Value = 1
            optImpressora(1).Value = 0
        End If
    End If
    optTipoResumo(0).Value = True
    optTipoResumo(1).Value = False
    optTipoResumo(0).SetFocus
    
    fltCaixa.Checked = True
    fltVendedor.Checked = False
    SaldoCaixa.Visible = True
    VentasGeral.Visible = False
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub PosicionaCampos(CamposCaixa As Boolean)
On Error GoTo dkfjdjkfdj
    
    If CamposCaixa = True Then
        
        Label1.Left = 240
        Label1.Caption = "Caixa Cadastrados |F5|"
        Label2.Left = 6000
        btVoltarData.Left = 6945
        mkData.Left = 7110
        cbCaixas.Left = 2400
        cbCaixas.Width = 3495
        btPassarData.Left = 8280
        btExibir.Left = 8600
    Else
        Label2.Left = 240
        btVoltarData.Left = 1065
        mkData.Left = 1230
        btPassarData.Left = 2400
        Label1.Left = 2640
        Label1.Caption = "Abertura de Caixa |F5|"
        cbCaixas.Left = 4800
        cbCaixas.Width = 3735
        btExibir.Left = 8600
    End If



Exit Sub
dkfjdjkfdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Verifica_Status_Atual_Caixa()
On Error GoTo Erro
Dim vCodcaixa As Integer
Dim vNomecaixa As String
Dim vCodOperadorCX As Integer
Dim Arr As Variant
Arr = Split(cbCaixas.Text, " - ", 2)

vCodcaixa = CInt(Arr(0))
vNomecaixa = CStr(Arr(1))
Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM caixas WHERE codigo=" & vCodcaixa & " AND Loja=" & Form1.lojaAtual.Recordset!codigo & " ORDER BY codigo")
    If optTipoResumo(0).Value = True Then
        
        
    
        lbNumAbertura = ""
        lbOperadorAbertura = ""
        lbHoraAbertura.Caption = ""
        lbDiaFechamento = ""
        lbOperadorFechamento = ""
        lbHoraFechamento.Caption = ""
        
        With consulta
            If .RecordCount = 1 Then
                If Trim(!status) = "A" Then
                    lbTituloOperador = "OPERADOR ATUAL:"
                    lbStatus.Caption = "<<Caixa Aberto>>"
                ElseIf Trim(!status) = "F" Then
                    lbTituloOperador = "ÚLTIMO OPERADOR:"
                    lbStatus.Caption = "<<Caixa Fechado>>"
                ElseIf IsNull(!status) = True Then
                    lbTituloOperador = "OPERADOR:"
                    lbStatus.Caption = "<<Caixa não Iniciado>>"
                End If
                vCodOperadorCX = !OperadorCX
                Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM usuario WHERE codigo=" & vCodOperadorCX & " ORDER BY codigo")
                
                If consulta.RecordCount = 1 Then
                    lbOperador.Caption = consulta!nome
                Else
                    lbOperador.Caption = ""
                End If
            Else
                MsgBox "Não existe este caixa cadastrado no sistema.", vbInformation, "Consulta de Caixa"
                Unload Me
            End If
        End With
    ElseIf optTipoResumo(1).Value = True Then
        If Len(Trim(cbCaixas.Text)) > 0 And cbCaixas.ListIndex >= 0 Then
            Set SAIDAS = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM caixas WHERE ControleCX='" & vControlesCX(cbCaixas.ListIndex + 1) & "' ORDER BY codigo")
            
            With consulta
                If .RecordCount > 1 Then
                    If Trim(!status) = "A" Then
                        lbTituloOperador = "OPERADOR ATUAL:"
                        lbStatus.Caption = "<<Caixa Aberto>>"
                    ElseIf Trim(!status) = "F" Then
                        lbTituloOperador = "OPERADOR:"
                        lbStatus.Caption = "<<Caixa Fechado>>"
                    End If
                Else
                    Set SAIDAS = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM abrircaixa WHERE ControleCX='" & vControlesCX(cbCaixas.ListIndex + 1) & "' AND TipoOperacao = 'F'")
                    
                    If Trim(consulta.RecordCount) <= 0 Then
                        lbTituloOperador = "OPERADOR ATUAL:"
                        lbStatus.Caption = "<<Caixa Aberto>>"
                    ElseIf Trim(consulta.RecordCount) > 0 Then
                        lbTituloOperador = "OPERADOR:"
                        lbStatus.Caption = "<<Caixa Fechado>>"
                    End If
                End If
                Arr = Split(cbCaixas.Text, " - ", 2)
                vCodOperadorCX = CInt(Arr(0))
                Set SAIDAS = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM usuario WHERE codigo=" & vCodOperadorCX & " ORDER BY codigo")
                
                If consulta.RecordCount = 1 Then
                    lbOperador.Caption = consulta!nome
                Else
                    lbOperador.Caption = ""
                End If
            End With
        End If
    End If

Exit Sub
Erro:
MsgBox Err.Description

End Sub

Private Sub Verifica_Aberturas()
On Error GoTo Erro
Dim vCodcaixa As Integer
Dim vNomecaixa As String
    
    If IsDate(mkData) = True Then
        vDateCaixa = CStr(Format(Trim(mkData.Text), "d/m/yy"))
    Else
        MsgBox "Data inválida.", vbInformation, "Consulta de Caixa"
        mkData.SelLength = Len(mkData)
        mkData.SetFocus
        Exit Sub
    End If
        
    If optTipoResumo(0).Value = True Then
        If cbCaixas.ListCount = 0 Then
            cbCaixas.Clear
            Dim cNomeCaixaAtual As String
            Set vControlesCX = Nothing
            
            Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT codigo, nome FROM caixas WHERE Loja=" & Form1.lojaAtual.Recordset!codigo & " ORDER BY codigo")
            
            With consulta
                If .RecordCount > 0 Then
                    While Not .EOF
                        vCodcaixa = CInt(!codigo)
                        vNomecaixa = Trim(!nome)
                        cbCaixas.AddItem CStr(vCodcaixa) & " - " & vNomecaixa
                        If cCodCaixa = vCodcaixa Then
                           cNomeCaixaAtual = vNomecaixa
                        End If
                        .MoveNext
                    Wend
                    cbCaixas.Text = cbCaixas.List(0)
                    'cbCaixas = vCodcaixa & " - " & comeCaixaAtual
                Else
                    MsgBox "Não existe nenhum caixa cadastrado.", vbInformation, "Consulta de Caixa"
                    Unload Me
                End If
            End With
        End If

    ElseIf optTipoResumo(1).Value = True Then
        
        cbCaixas.Clear
        Set vControlesCX = Nothing

        If IsDate(mkData) = True And Len(Trim(mkData)) > 0 Then
            Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT abrircaixa.ObjetoCaixa, CAST(abrircaixa.codcaixa AS nvarchar) + ' - ' + usuario.nome + ' aberto às ' + CONVERT(nvarchar, abrircaixa.Hora, 8) " & _
            "AS OperadorCaixa, abrircaixa.ControleCx, abrircaixa.data FROM abrircaixa INNER JOIN usuario ON abrircaixa.codcaixa = usuario.codigo WHERE (abrircaixa.TipoOperacao = 'A') AND " & _
            "(abrircaixa.conta = '1.1') AND (abrircaixa.data = '" & Format(mkData, "mm/dd/yyyy") & "') GROUP BY abrircaixa.data, abrircaixa.Hora, abrircaixa.ControleCx, abrircaixa.ObjetoCaixa, " & _
            "abrircaixa.codcaixa, usuario.nome ORDER BY abrircaixa.data")
            
            With consulta
                If .RecordCount > 0 Then
                    While Not .EOF
                        vControlesCX.Add Trim(!controlecx)
                        cbCaixas.AddItem Trim(!OperadorCaixa)
                        .MoveNext
                    Wend
                    cbCaixas.Text = cbCaixas.List(0)
                Else
                    MsgBox "Não existe nenhum abertuda de caixa cadastrada.", vbInformation, "Consulta de Caixa"
                    Exit Sub
                End If
            End With
        End If
    End If

    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Verifica_Status_Caixa()
On Error GoTo Erro
Dim vCodcaixa As Integer
Dim vNomecaixa As String
Dim vCodOperadorCX As Integer
Dim Arr As Variant
Dim vControleCXF As String
    
    
    
    If IsDate(mkData) = True Then
        vDateCaixa = CStr(Format(Trim(mkData.Text), "d/m/yy"))
    Else
        MsgBox "Data inválida.", vbInformation, "Consulta de Caixa"
        mkData.SelLength = Len(mkData)
        mkData.SetFocus
        Exit Sub
    End If
        
    lbNumAbertura = ""
    lbOperadorAbertura = ""
    lbHoraAbertura.Caption = ""
    lbDiaFechamento = ""
    lbOperadorFechamento = ""
    lbHoraFechamento.Caption = ""
    SaldoCaixa.Clear
        
    If optTipoResumo(0).Value = True Then
        
        Arr = Split(cbCaixas.Text, " - ", 2)
        vCodcaixa = CInt(Arr(0))
        vNomecaixa = CStr(Arr(1))
        Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM caixas WHERE codigo=" & vCodcaixa & " AND Loja=" & Form1.lojaAtual.Recordset!codigo & " ORDER BY codigo")
        
    
    ElseIf optTipoResumo(1).Value = True And Len(Trim(cbCaixas.Text)) > 0 Then
        
        Arr = Split(cbCaixas.Text, " - ", 2)
        vCodcaixa = CInt(Arr(0))
        Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM usuario WHERE codigo=" & vCodcaixa & " ORDER BY codigo")
        
        If consulta.RecordCount > 0 Then
            lbOperadorAbertura = consulta!nome
            lbOperadorFechamento = consulta!nome
        End If
        If Len(Trim(cbCaixas.Text)) > 0 Then
            Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM abrircaixa WHERE controlecx='" & vControlesCX(IIf(cbCaixas.ListIndex < 0, 0, cbCaixas.ListIndex) + 1) & "' and conta='1.1' and TipoOperacao = 'A'")
            
            If consulta.RecordCount > 0 Then
                Label6.Caption = "ULTIMA ABERTURA DIA " & consulta!Data
                lbNumAbertura = 1
                lbHoraAbertura = consulta!Hora
            End If
            Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM abrircaixa WHERE controlecx='" & vControlesCX(IIf(cbCaixas.ListIndex < 0, 0, cbCaixas.ListIndex) + 1) & "' and conta='1.1' and TipoOperacao = 'F'")
            
            If consulta.RecordCount > 0 Then
                lbDiaFechamento = consulta!Data
                lbHoraFechamento = consulta!Hora
            End If
        End If
        Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("select * from caixa where codigo=null")
        
        Exit Sub
    ElseIf Len(Trim(cbCaixas.Text)) <= 0 Then
        Exit Sub
    End If
    
    With datPrimaryrs
        If .RecordCount = 1 Then
            'CONTA O NÚMERO DE ABERTURAS
            Set abrir = dDaoDinnamusGeral.GerarResultSet("SELECT DISTINCT ControleCx FROM abrircaixa WHERE data='" & Format(vDateCaixa, "m/d/yy") & "' AND ObjetoCaixa =" & vCodcaixa & " AND TipoOperacao = 'A' AND Hora IS NOT NULL")
            
            If abrir.RecordCount > 0 Then
                lbNumAbertura = CStr(abrir.RecordCount)
                'vDateCaixa = CStr(Format(vDateCaixa, "m/d/yy"))
                Label6.Caption = "ABERTURA"
            Else
                Dim vContador As Boolean
                Dim vI As Integer
                vContador = False
                vDateCaixa = CStr(DateAdd("d", -1, CDate(vDateCaixa)))
                While vContador = False
                    Set abrir = dDaoDinnamusGeral.GerarResultSet("SELECT DISTINCT ControleCx FROM abrircaixa WHERE data='" & CStr(Format(vDateCaixa, "m/d/yy")) & "' AND ObjetoCaixa =" & vCodcaixa & " AND TipoOperacao = 'A' AND Hora IS NOT NULL")
                    
                    If abrir.RecordCount > 0 Then
                        lbNumAbertura = CStr(abrir.RecordCount)
                        Label6.Caption = "ULTIMA ABERTURA DIA " & vDateCaixa
                        vDateCaixa = vDateCaixa
                        vContador = True
                        vI = 0
                    Else
                        vDateCaixa = DateAdd("d", -1, CDate(vDateCaixa))
                        vI = vI + 1
                        If vI = 10 Then
                            Set abrir = dDaoDinnamusGeral.GerarResultSet("SELECT DISTINCT data FROM abrircaixa WHERE data<='" & CStr(Format(vDateCaixa, "m/d/yy")) & "' AND ObjetoCaixa =" & vCodcaixa & " AND TipoOperacao = 'A' AND Hora IS NOT NULL ORDER BY data DESC")
                            
                            If abrir.RecordCount > 0 Then
                                abrir.MoveFirst
                                vDateCaixa = CStr(Format(abrir!Data, "m/d/yy"))
                                vContador = True
                                vI = 0
                            Else
                                MsgBox "Este caixa não possui abertura abaixo desse período.", vbInformation, "DinnamuS - Caixa"
                                Exit Sub
                            End If
                        End If
                    End If
                Wend
            End If
            
            'Localiza a primeira abertura e o seu operador
            Set abrir = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM abrircaixa WHERE data='" & Format(vDateCaixa, "m/d/yy") & "' AND ObjetoCaixa =" & vCodcaixa & " AND TipoOperacao = 'A' AND Hora IS NOT NULL ORDER BY Hora")
            
            If abrir.RecordCount > 0 Then
                abrir.MoveFirst
                lbHoraAbertura.Caption = abrir!Hora
                vCodOperadorCX = abrir!CODCAIXA
                abrir.MoveLast
                vControleCXF = abrir!controlecx
                Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM usuario WHERE codigo=" & vCodOperadorCX & " ORDER BY codigo")
                
                If consulta.RecordCount = 1 Then
                    lbOperadorAbertura.Caption = consulta!nome
                Else
                    lbOperadorAbertura.Caption = ""
                End If
            End If
            
            'Localiza o último fechamento e o seu operador
            If Len(vControleCXF) > 0 Then
                Set abrir = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM abrircaixa WHERE data>='" & Format(vDateCaixa, "mm/dd/yy") & "' AND ObjetoCaixa =" & vCodcaixa & " AND ControleCX='" & vControleCXF & "' AND TipoOperacao = 'F' AND Hora IS NOT NULL")
                
            Else
                Set abrir = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM abrircaixa WHERE data='" & Format(vDateCaixa, "mm/dd/yy") & "' AND ObjetoCaixa =" & vCodcaixa & " AND TipoOperacao = 'F' AND Hora IS NOT NULL")
                
            End If
            If abrir.RecordCount > 0 Then
                abrir.MoveFirst
                lbDiaFechamento.Caption = Format(Trim(abrir!Data), "d/m/yy")
                lbHoraFechamento.Caption = abrir!Hora
                vCodOperadorCX = abrir!CODCAIXA
                Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM usuario WHERE codigo=" & vCodOperadorCX & " ORDER BY codigo")
                
                If consulta.RecordCount = 1 Then
                    lbOperadorFechamento.Caption = consulta!nome
                Else
                    lbOperadorFechamento.Caption = ""
                End If
            End If
        Else
            MsgBox "Não existe este caixa cadastrado no sistema.", vbInformation, "Consulta de Caixa"
            Unload Me
        End If
    End With

    Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("select * from caixa where codigo=null")
    
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Monta_Resumo_Caixa()
On Error GoTo Erro
Dim nTotalGeral As Currency
Dim vCodcaixa As Integer
Dim vNomecaixa As String
Dim Arr As Variant
        
        vControleCXInicio = ""
        vControlesCXDia = ""
        vControlesCXDiaCrystal = ""
        
        If optTipoResumo(0).Value = True Then
            
            Arr = Split(cbCaixas.Text, " - ", 2)
            vCodcaixa = CInt(Arr(0))
            vNomecaixa = CStr(Arr(1))
        
            'Armazena o ControleCX da primeira abertura
            Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM abrircaixa WHERE data='" & Format(vDateCaixa, "mm/dd/yy") & "' AND ObjetoCaixa =" & vCodcaixa & " AND TipoOperacao = 'A' AND Hora IS NOT NULL ORDER BY Hora")
            
            If consulta.RecordCount > 0 Then
                consulta.MoveFirst
                vControleCXInicio = consulta!controlecx
            Else
                Exit Sub
            End If
            
            'Monta a string com os controlesCX
            Set abrir = dDaoDinnamusGeral.GerarResultSet("SELECT DISTINCT ControleCx FROM abrircaixa WHERE data='" & Format(vDateCaixa, "mm/dd/yy") & "' AND ObjetoCaixa =" & vCodcaixa & " AND TipoOperacao = 'A' AND Hora IS NOT NULL")
            
            With abrir
                If abrir.RecordCount > 0 Then
                    vControlesCXDia = "(ControleCx="
                    vControlesCXDiaCrystal = "({dadosorc.ControleCx}="
                    While Not .EOF
                        vControlesCXDia = vControlesCXDia & "'" & !controlecx & "' OR ControleCx="
                        vControlesCXDiaCrystal = vControlesCXDiaCrystal & "'" & !controlecx & "' OR {dadosorc.ControleCx}="
                        .MoveNext
                    Wend
                    vControlesCXDia = Left(vControlesCXDia, (Len(vControlesCXDia) - 15))
                    vControlesCXDia = vControlesCXDia & ") "
                    vControlesCXDiaCrystal = Left(vControlesCXDiaCrystal, (Len(vControlesCXDiaCrystal) - 26))
                    vControlesCXDiaCrystal = vControlesCXDiaCrystal & ") "
                End If
            End With

        ElseIf optTipoResumo(1).Value = True And Len(Trim(cbCaixas.Text)) > 0 Then
            
            Arr = Split(cbCaixas.Text, " - ", 2)
            vCodcaixa = CInt(Arr(0))
            Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT * FROM usuario WHERE codigo=" & vCodcaixa & " ORDER BY codigo")
            
            If consulta.RecordCount > 0 Then
                vNomecaixa = consulta!nome
            End If
            
            'Armazena o ControleCX da primeira abertura
            vControleCXInicio = vControlesCX(IIf(cbCaixas.ListIndex < 0, 0, cbCaixas.ListIndex) + 1)
            
            'Monta a string com os controlesCX
            vControlesCXDia = "(ControleCx='" & vControlesCX(IIf(cbCaixas.ListIndex < 0, 0, cbCaixas.ListIndex) + 1) & "') "
            vControlesCXDiaCrystal = "({dadosorc.ControleCx}='" & vControlesCX(IIf(cbCaixas.ListIndex < 0, 0, cbCaixas.ListIndex) + 1) & "') "
        
        ElseIf Len(Trim(cbCaixas.Text)) <= 0 Then
            Exit Sub
        End If
        
        SALDOFINAL = 0
        SaldoCX = 0
        TOTALS = 0
        TOTALE = 0
        
        
        dDaoDinnamusGeral.ExecutaSQL "delete from saldocaixa  where controleCx='CONSULTA_GERAL'"
      
              
            Set plano = dDaoDinnamusGeral.GerarResultSet("select * from planodecontas where conta like '1%' and origem = 'A' and loja=" & Form1.lojaAtual.Recordset!codigo)
            
            
            With plano
                If plano.RecordCount > 0 Then
                   vContador = 0
                   plano.MoveFirst
                   nTotalGeral = 0
                   While Not plano.EOF
                             vContador = vContador + 1
                             lbProcesso = " Processando Plano de Contas - " & vContador
                             lbProcesso.Refresh
                             'ConsultaCaixa.Refresh
                            ' abrir.Recordset.AddNew
                            ' abrir.Recordset!Data = mkData
                            ' abrir.Recordset!conta = plano.Recordset!conta
                            ' abrir.Recordset!CODCAIXA = Form1.CodOperadorCaixa
                            ' abrir.Recordset!ObjetoCaixa = Form1.CODCAIXA
                            ' abrir.Recordset!descricao = plano.Recordset!descricao
                            ' abrir.Recordset!controlecx = "CONSULTA_GERAL"
                             
                             Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("select sum(valor) as TotalAbertura from caixa where conta='" & plano!conta & "' and tipo='Entrada' and inicio='S' and ControleCx='" & vControleCXInicio & "'")
                             
                             nTotalAbertura = IIf(IsNull(datPrimaryrs!totalabertura), 0, datPrimaryrs!totalabertura)
                             
                             nTotalSangria = 0
                             nTotalReforco = 0
                             
                             Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("select sum(valor) as TotalRecebimento from Pagtoorc where forma='" & plano!conta & "' and ControleCx='" & vControleCXInicio & "'")
                             
                             nTotalRecebimento = IIf(IsNull(datPrimaryrs!TotalRecebimento), 0, datPrimaryrs!TotalRecebimento)
                             
                             Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("select sum(valor) as TotalRecebimento from PagtoServico where forma='" & plano!conta & "' and ControleCx='" & vControleCXInicio & "'")
                             
                             nTotalRecebimentoOS = IIf(IsNull(datPrimaryrs!TotalRecebimento), 0, datPrimaryrs!TotalRecebimento)
                             
                             
                             Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("select sum(valor) as TotalSaidaCx from caixa where conta='" & plano!conta & "' and tipo='Saída' AND INICIO = 'P' and ControleCx='" & vControleCXInicio & "'")
                             
                             nTotalSaidaCX = IIf(IsNull(datPrimaryrs!TotalSaidaCx), 0, datPrimaryrs!TotalSaidaCx)
                             
                             ''datPrimaryrs.RecordSource = "select sum(valor) as TotalEntCC from caixa where contrapartida='" & plano.Recordset!conta & "' and tipo='Saída' AND INICIO = 'P' and ControleCx='" & Cod_Controle_Caixa & "'"
                             '' datPrimaryrs.Refresh
                             nTotalSCCCX = 0 'IIf(IsNull(datPrimaryrs.Recordset!TotalEntCC), 0, datPrimaryrs.Recordset!TotalEntCC)
                             
                             '' datPrimaryrs.RecordSource = "select sum(valor) as TotalSaiCC from caixa where contrapartida='" & plano.Recordset!conta & "' and tipo='Entrada' and ControleCx='" & Cod_Controle_Caixa & "'"
                             '' datPrimaryrs.Refresh
                             nTotalECCCX = 0 ' IIf(IsNull(datPrimaryrs.Recordset!TotalsaiCC), 0, datPrimaryrs.Recordset!TotalsaiCC)

                             
                             If Trim(plano!conta) = "1.1" Then
                                SaldoCX = CCur(nTotalRecebimento) + nTotalRecebimentoOS
                                SALDOFINAL = CCur(nTotalRecebimento) + CCur(nTotalAbertura) + nTotalRecebimentoOS
                             End If
                             
                             'abrir.Recordset!abertura = nTotalAbertura
                             'abrir.Recordset!sangria = nTotalSangria
                             'abrir.Recordset!reforco = nTotalReforco
                             'abrir.Recordset!pagamento = nTotalSaidaCX + nTotalSCCCX
                             nSaldoConta = (nTotalRecebimento - nTotalSaidaCX) + (nTotalECCCX - nTotalSCCCX)
                             'abrir.Recordset!recebimento = nTotalRecebimento - nTotalECCCX + nTotalRecebimentoOS
                             nTotalGeral = nTotalGeral + nTotalRecebimento - nTotalECCCX + nTotalRecebimentoOS
                             'abrir.Recordset!fechamento = (nTotalAbertura + nTotalReforco + nSaldoConta) - nTotalSangria
                             'abrir.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                             'abrir.Recordset.Update
                             
                              dDaoDinnamusGeral.ExecutaSQL "insert into saldocaixa(data,descricao,objetocaixa,codcaixa,controlecx,abertura,sangria,reforco,pagamento,recebimento,fechamento,loja,conta) values " & _
                                "('" & Format(Date, "mm/dd/yy") & "','" & plano!descricao & "'," & cCodCaixa & "," & CodOperadorCaixa & ",'CONSULTA_GERAL'," & Replace(CStr(nTotalAbertura), ",", ".") & "," & Replace(CStr(nTotalSangria), ",", ".") & "," & Replace(CStr(nTotalReforco), ",", ".") & "," & Replace(CStr(nTotalSaidaCX + nTotalSCCCX), ",", ".") & "," & Replace(CStr(nTotalRecebimento - nTotalECCCX + nTotalRecebimentoOS), ",", ".") & "," & Replace(CStr((nTotalAbertura + nTotalReforco + nSaldoConta) - nTotalSangria), ",", ".") & "," & Form1.lojaAtual.Recordset!codigo & ",'" & plano!conta & "')"
                             
                             MontaPorFormasDePagamento plano!conta, CInt(CodOperadorCaixa), CInt(cCodCaixa), vControleCXInicio
                             plano.MoveNext
                   Wend
                   totalgeral = nTotalGeral
                   Set datPrimaryrs = dDaoDinnamusGeral.GerarResultSet("select * from caixa where codigo=null")
                   If Not abrir Is Nothing Then
                      abrir.MoveFirst
                   End If
                End If
           End With
       MontatotaisPorVendedor
       Exibe_Saldo_Caixa
       lbProcesso = ""
       lbProcesso.Refresh
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub MontaPorFormasDePagamento(cConta As String, nCodCaixa As Integer, nObjetoCaixa As Integer, CodControleCX As String)
On Error GoTo dkfjdjkfdj

'DetalheFormas.RecordSource = "SELECT pagtoorc.grupoforma, SUM(pagtoorc.valor) AS valorforma FROM pagtoorc INNER JOIN dadosorc ON dadosorc.codigo = pagtoorc.codigo " & _
 '                            "WHERE dadosorc.recebido = 'S' AND pagtoorc.forma = '" & cConta & "' AND (dadosorc." & Right(vControlesCXDia, (Len(vControlesCXDia) - 1)) & " GROUP BY pagtoorc.grupoforma"
                             
Set DetalheFormas = dDaoDinnamusGeral.GerarResultSet("SELECT pagtoorc.grupoforma, SUM(pagtoorc.valor) AS valorforma FROM pagtoorc INNER JOIN dadosorc ON dadosorc.codigo = pagtoorc.codigo " & _
                             "WHERE (dadosorc.recebido = 'S' OR dadosorc.recebido = 'R') AND pagtoorc.forma = '" & cConta & "' AND pagtoorc.ControleCx = '" & CodControleCX & "' GROUP BY pagtoorc.grupoforma" & _
                             " union " & _
                             "SELECT pagtoServico.grupoforma+ '-(OS)', SUM(pagtoServico.valor) AS valorforma " & _
                             "FROM pagtoServico INNER JOIN Atendimento " & _
                             "ON Atendimento.codigo = pagtoServico.codigo " & _
                             "WHERE pagtoServico.forma = '" & cConta & "' " & _
                             "AND pagtoServico.ControleCx = '" & CodControleCX & "' " & _
                             "GROUP BY pagtoServico.grupoforma+'-(OS)'")
                             

With DetalheFormas
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                    
                  'abrir.Recordset.AddNew
                  'abrir.Recordset!Data = date
                  'abrir.Recordset!descricao = "   " & LCase(!GRUPOFORMA)
                  'abrir.Recordset!ObjetoCaixa = nObjetoCaixa
                  'abrir.Recordset!CODCAIXA = nCodCaixa
                  'abrir.Recordset!recebimento = !ValorForma
                  'abrir.Recordset!controlecx = "CONSULTA_GERAL"
                  'abrir.Recordset.Update
                  dDaoDinnamusGeral.ExecutaSQL "insert into saldocaixa(data,descricao,objetocaixa,codcaixa,recebimento,controlecx) values " & _
                  "('" & Format(Date, "mm/dd/yy") & "','" & "   " & LCase(!GRUPOFORMA) & "'," & nObjetoCaixa & "," & nCodCaixa & "," & Replace(CStr(!ValorForma), ",", ".") & ",'CONSULTA_GERAL')"
                  .MoveNext
        Wend
     End If
End With
Exit Sub
dkfjdjkfdj:
MsgBox Err.Description
End Sub

Private Sub MontatotaisPorVendedor()
   On Error GoTo dskdjskjd
    nTotalEntradas = 0
    
    Set ENTRADAS = dDaoDinnamusGeral.GerarResultSet("SELECT CODIGO,DESCRICAO,VALOR FROM CAIXA WHERE " & vControlesCXDia & " AND INICIO='P' AND CODIGOORC is NULL AND TIPO='Entrada' AND LOJA=" & Form1.lojaAtual.Recordset!codigo)
    
    With ENTRADAS
         If .RecordCount > 0 Then
            vContador = 0
            .MoveFirst
            While Not .EOF
                   vContador = vContador + 1
                   lbProcesso = " Processando Entradas no Caixa - " & vContador
                   lbProcesso.Refresh
                   nTotalEntradas = nTotalEntradas + !valor
                   .MoveNext
            Wend
         End If
    End With
    TOTALE = nTotalEntradas
    
    nTotalSaidas = 0
    Set SAIDAS = dDaoDinnamusGeral.GerarResultSet("SELECT CODIGO,DESCRICAO,VALOR FROM CAIXA WHERE " & vControlesCXDia & " AND INICIO='P' AND CODIGOORC is NULL AND TIPO='Saída' AND LOJA=" & Form1.lojaAtual.Recordset!codigo)

    With SAIDAS
         If .RecordCount > 0 Then
            vContador = 0
            .MoveFirst
            While Not .EOF
                   vContador = vContador + 1
                   lbProcesso = " Processando Entradas no Caixa - " & vContador
                   lbProcesso.Refresh
                   nTotalSaidas = nTotalSaidas + !valor
                   .MoveNext
            Wend
            
         End If
    End With
    TOTALS = nTotalSaidas
    SALDOFINAL = (CCur(SALDOFINAL) + CCur(nTotalEntradas)) - CCur(nTotalSaidas)
    SaldoCX = CCur(SaldoCX) + CCur(nTotalEntradas) - CCur(nTotalSaidas)
    

Exit Sub
dskdjskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Exibe_Saldo_Caixa()
On Error GoTo Erro
        
    Set abrir = dDaoDinnamusGeral.GerarResultSet("select * from saldocaixa  where controleCx='CONSULTA_GERAL'")
    
    
    With abrir
        .MoveFirst
        SaldoCaixa.Clear
        VentasGeral.Clear
        'SaldoCaixa.AddItem ""
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem "DEMONSTRATIVO DE CAIXA"
        SaldoCaixa.AddItem "  Caixa: " & cbCaixas.Text
        SaldoCaixa.AddItem "  Dia: " & Format(vDateCaixa, "d/m/yyyy")
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem "INÍCIO DO DIA:"
        SaldoCaixa.AddItem "  N° de Aberturas: " & lbNumAbertura.Caption
        SaldoCaixa.AddItem "  Primeira Abertura: " & lbHoraAbertura.Caption
        SaldoCaixa.AddItem "  Operador:" & lbOperadorAbertura.Caption
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem "ENCERRAMENTO DO DIA:"
        SaldoCaixa.AddItem "  Fechamento Final: " & lbDiaFechamento.Caption
        SaldoCaixa.AddItem "  Hora Fechamento: " & lbHoraFechamento.Caption
        SaldoCaixa.AddItem "  Operador: " & lbOperadorFechamento.Caption
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem "ABERTURA:"
        SaldoCaixa.AddItem "-----------------------------------------------"
        .Find ("CONTA='1.1'")
        If Not .EOF Then
            SaldoCaixa.AddItem "ABERTURA DO CAIXA   R$ " & Format(!abertura, "##,###0.00")
        End If
        SaldoCaixa.AddItem "----------------------------------------------"
        SaldoCaixa.AddItem "FATURAMENTO DE VENDA:"
        .MoveFirst
        Dim strValor As String
        While Not .EOF
               cDescricao = Padl(IIf(IsNull(!conta), " ", Trim(!conta)), 3, " ")
               cDescricao = cDescricao & "  " & Trim(Left(Trim(!descricao), 25))
               strValor = Padl(IIf(IsNull(!Recebimento), 0, "R$ " & Format(!Recebimento, "###,##0.00")), 0)
               cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
               cDescricao = cDescricao & strValor
               If Not IsNull(!conta) Then
                 nTotalFormas = nTotalFormas + !Recebimento
               End If
               SaldoCaixa.AddItem cDescricao
               .MoveNext
        Wend
        SaldoCaixa.AddItem "-----------------------------------------------"
        cDescricao = "FATURAMENTO"
        strValor = Padl(IIf(IsNull(nTotalFormas), 0, "R$ " & Format(nTotalFormas, "###,##0.00")), 0)
        cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
        cDescricao = cDescricao & strValor
        SaldoCaixa.AddItem cDescricao
        
        strValor = ""
        cDescricao = ""
        Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT count(codigo) AS Totalvendas FROM dadosorc WHERE recebido='S' AND " & vControlesCXDia)
        
        If consulta.RecordCount > 0 Then
            consulta.MoveFirst
            strValor = Padl(consulta!Totalvendas, 0)
        Else
            strValor = "0"
        End If
        cDescricao = "QT DE VENDAS"
        cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
        cDescricao = cDescricao & strValor
        SaldoCaixa.AddItem cDescricao
        
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem ""
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem "(+)REFORÇO DE CAIXA  **************************"
        SaldoCaixa.AddItem " "
        With ENTRADAS
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          cDescricao = Trim(Left(Trim(!descricao), 22))
                          If Len(cDecricao) < 22 Then
                             cDescricao = cDescricao & Space(22 - Len(cDescricao))
                          End If
                          SaldoCaixa.AddItem Padr(IIf(IsNull(!codigo), " ", !codigo), 3, " ") & "  " & cDescricao & Padl(IIf(IsNull(!valor), 0, "R$ " & Format(!valor, "###,##0.00")), 15)
                          .MoveNext
                Wend
                SaldoCaixa.AddItem "-----------------------------------------------"
                SaldoCaixa.AddItem "TOT.ENTRADAS" & Space(17) & Padl(IIf(IsNull(TOTALE), 0, "R$ " & Format(TOTALE, "###,##0.00")), 16)
                SaldoCaixa.AddItem "-----------------------------------------------"
            Else
                SaldoCaixa.AddItem "*** Sem Reforços ***"
            End If
        End With
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem "(-)SAIDAS DE CAIXA  **************************"
        SaldoCaixa.AddItem " "
        With SAIDAS
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                         cDescricao = Trim(Left(Trim(!descricao), 22))
                         If Len(cDecricao) < 22 Then
                            cDescricao = cDescricao & Space(22 - Len(cDescricao))
                         End If
                         SaldoCaixa.AddItem Padr(IIf(IsNull(!codigo), " ", !codigo), 3, " ") & "  " & cDescricao & Padl(IIf(IsNull(!valor), 0, "R$ " & Format(!valor, "###,##0.00")), 15)
                         .MoveNext
               Wend
               SaldoCaixa.AddItem "-----------------------------------------------"
               SaldoCaixa.AddItem "TOT.SAIDAS  " & Space(17) & Padl(IIf(IsNull(TOTALS), 0, "R$ " & Format(TOTALS, "###,##0.00")), 16)
               SaldoCaixa.AddItem "-----------------------------------------------"
            Else
               SaldoCaixa.AddItem "*** Sem Saídas ***"
            End If
        End With
        
        
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem "SALDO ATUAL=(DINH.)+(REFORCO)-(SAIDA)"
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem "R$ " & Format(Trim(SaldoCX), "###,##0.00")
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem "TOTAL EM CX.=(DINH.)+(REFORCO)-(SAIDA)+(FUNDO)"
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem "R$ " & Format(Trim(SALDOFINAL), "###,##0.00")
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem "RESUMO POR VENDEDOR                            "
        SaldoCaixa.AddItem "-----------------------------------------------"
        
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem "ORÇAMENTOS RECEBIDOS                           "
        VentasGeral.AddItem " "
        
        Dim vCodigoVendedor As Integer
        Dim vTotalVendedor As Currency
        Set Relatorio = dDaoDinnamusGeral.GerarResultSet("select DISTINCT CodigoVendedor from final_total_vendedor where " & vControlesCXDia & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " order by codigovendedor")
        
        If Relatorio.RecordCount > 0 Then
            vContador = 0
            Relatorio.MoveFirst
            While Not Relatorio.EOF
                vCodigoVendedor = IIf(IsNull(Relatorio!CodigoVendedor) = True, 0, Relatorio!CodigoVendedor)
                vContador = vContador + 1
                lbProcesso = " Calculando os Totais de Vendas dos Vendedores - " & vContador
                lbProcesso.Refresh
                Set consulta = dDaoDinnamusGeral.GerarResultSet("select  CodigoVendedor , Vendedor,  ValorVendedor from final_total_vendedor where " & vControlesCXDia & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " AND (CodigoVendedor=" & vCodigoVendedor & ")")
                
                With consulta
                    If .RecordCount > 0 Then
                        .MoveFirst
                        vTotalVendedor = 0
                        While Not .EOF
                            vTotalVendedor = vTotalVendedor + CCur(!ValorVendedor)
                            .MoveNext
                        Wend
                        .MoveFirst
                        cDescricao = Padr(IIf(IsNull(!CodigoVendedor), " ", !CodigoVendedor), 3, " ") & "  " & Trim(Left(Trim(!vendedor), 25))
                        strValor = "R$ " & Padl(IIf(IsNull(vTotalVendedor), 0, Format(vTotalVendedor, "###,##0.00")), 0)
                        cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
                        cDescricao = cDescricao & strValor
                        SaldoCaixa.AddItem cDescricao
                        .MoveNext
                    End If
                End With
                
                Relatorio.MoveNext
            Wend
        End If
        VentasGeral.AddItem "-----------------------------------------------"
        VentasGeral.AddItem cDescricao
        VentasGeral.AddItem "-----------------------------------------------"
        Exibe_Venda_Geral
        
        VentasGeral.AddItem "-----------------------------------------------"
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        VentasGeral.AddItem " "
        
        SaldoCaixa.AddItem "-----------------------------------------------"
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
        SaldoCaixa.AddItem " "
    End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Exibe_Venda_Geral()
On Error GoTo Erro
    Dim cCodOrcamento, cDataorcamento, cCliente, cValotNota, cLinha As String
    Dim cSequencial As String

    vContador2 = 0
    
    Set consulta = dDaoDinnamusGeral.GerarResultSet("SELECT " & "rtrim(ltrim(cast(max(do.codigocotacao) as varchar)))+ '-'+ rtrim(ltrim(cast(max(do.CodigoOrcamento) as varchar))) Sequencial" & ", do.codigo, max(do.data) data, max(do.codvendedor) codvendedor,max(do.vendedor) vendedor , max(do.codcliente) codcliente, max(do.cliente) cliente, max(do.totalbruto) valor, isnull(max(nu.docgerado),0) docgerado FROM  dadosorc do left outer join notasunificadas nu on do.codigo=nu.nota WHERE do.recebido = 'S' AND do.Loja=" & Form1.lojaAtual.Recordset!codigo & " AND " & vControlesCXDia & "  group by do.codigo order by max(feito),isnull(max(nu.docgerado),0),codigo  ")
    
    With consulta
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                vContador2 = vContador2 + 1
                lbProcesso = " Orçamentos: " & vContador2
                cSequencial = IIf(IsNull(!Sequencial), "", !Sequencial)
                cCodOrcamento = "- Cod: " & Padr(IIf(IsNull(!codigo), "0", !codigo), 3, " ") & " (" & Trim(Left(Trim(IIf(IsNull(!CODVENDEDOR), " ", !CODVENDEDOR) & ")" & IIf(IsNull(!vendedor), " ", !vendedor)), 23))
                cDataorcamento = CStr(IIf(IsNull(!Data) = False, (Format(CDate(!Data), "dd/mm/yyyy")), " "))
                cLinha = cCodOrcamento & Space(45 - (Len(Left(cCodOrcamento, 34)) + Len(cDataorcamento)))
                cLinha = cLinha & cDataorcamento
                VentasGeral.AddItem cLinha
                If Len(Trim(cSequencial)) > 0 Then
                   VentasGeral.AddItem "  Sequencia :" & cSequencial
                End If
                cCliente = "  Cliente: " & Padr(IIf(IsNull(!CodCliente), "0", !CodCliente), 0, " ") & " - " & Trim(Left(Trim(IIf(IsNull(!Cliente), " ", !Cliente)), 23))
                cValotNota = "R$ " & Padl(IIf(IsNull(!valor), 0, Format(!valor, "###,##0.00")), 0)
                cLinha = cCliente & Space(45 - IIf((Len(cCliente) + Len(cValotNota)) > 45, 0, Len(cCliente) + Len(cValotNota)))
                cLinha = cLinha & cValotNota
                VentasGeral.AddItem cLinha
                VentasGeral.AddItem "  >> FORMA DE PAGAMENTO <<<<<<<<<<<<<<<<<<<<<<"
                ExibirFormaDePagamentoVenda (!codigo)
                If !docgerado <> 0 Then
                   VentasGeral.AddItem "  >>UNIFICACAO No " & !docgerado
                End If
                
                VentasGeral.AddItem ""
                .MoveNext
            Wend
            VentasGeral.AddItem " "
        End If
    End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Function ExibirFormaDePagamentoVenda(nCodigo As Long) As String
On Error GoTo kjfdkfjdk
Dim cLinha As String
Dim rstDadosCheques As ADODB.Recordset
Dim rstDadosFormasPagamento As ADODB.Recordset

Set rstDadosFormasPagamento = dDaoDinnamusGeral.GerarResultSet("select grupoforma,valor,destino,controle from pagtoorc where codigo=" & nCodigo)
With rstDadosFormasPagamento
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              cLinha = "  " & Left(Trim(!GRUPOFORMA), 20) & "  - " & Padl(CStr(Format(!valor, "R$ ###,##0.00")), 10)
              VentasGeral.AddItem cLinha
              If IIf(IsNull(!destino), "", !destino) = "Cheques Recebidos" Or IIf(IsNull(!destino), "", !destino) = "A Receber & Crediario" Or IIf(IsNull(!destino), "", !destino) = "Cartao de Credito" Then
                 Set rstDadosCheques = dDaoDinnamusGeral.GerarResultSet(" select data,valor  from parcorc where codigo='" & nCodigo & "' and controle='" & !controle & "' order by idunico")
                 With rstDadosCheques
                      If .RecordCount > 0 Then
                         .MoveFirst
                         While Not .EOF
                                   VentasGeral.AddItem "    Valor : " & Format(!valor, "###,##0.00") & " Vencto: " & Format(!Data, "mm/dd/yyyy")
                                   .MoveNext
                         Wend
                      End If
                 End With
              End If
              .MoveNext
        Wend
     End If
End With
ExibirFormaDePagamentoVenda = cLinha


Exit Function
kjfdkfjdk:
MsgBox Err.Description

End Function
Private Sub cbCaixas_Click()
On Error GoTo Erro
        
        Verifica_Status_Caixa
        Verifica_Status_Atual_Caixa

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCaixas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Verifica_Status_Caixa
        Verifica_Status_Atual_Caixa
        If optTipoResumo(0).Value = True Then
            mkData.SelLength = Len(mkData.Text)
            mkData.SetFocus
        Else
            btExibir.SetFocus
        End If
    End If
    KeyAscii = 0
End Sub

Private Sub Form_Load()

If dDaoDinnamusGeral Is Nothing Then Set dDaoDinnamusGeral = New DAO_DinnamuS.Conexao

dDaoDinnamusGeral.AbrirConexaoUniversal True

optTipoResumo(0).Value = True

End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoDinnamusGeral.FechaConexaoUniversal , True
End Sub

Private Sub mkData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Verifica_Aberturas
        Verifica_Status_Caixa
        If optTipoResumo(0).Value = True Then
            btExibir.SetFocus
        Else
            cbCaixas.SetFocus
        End If
    End If
End Sub

Private Sub btExibir_Click()
On Error GoTo Erro
    lbProcesso = ""
    Monta_Resumo_Caixa
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btPassarData_Click()
On Error GoTo Erro
    Dim vData As String
    If IsDate(mkData.Text) = True Then
        vData = CDate(Format(Trim(mkData.Text), "d/m/yy"))
        mkData.Text = DateAdd("d", 1, vData)
        btPassarData.Enabled = False
        Verifica_Aberturas
        Verifica_Status_Caixa
        btPassarData.Enabled = True
    Else
        MsgBox "Data inválida.", vbInformation, "Consulta de Caixa"
        mkData.SelLength = Len(mkData)
        mkData.SetFocus
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btVoltarData_Click()
On Error GoTo Erro
    Dim vData As String
    If IsDate(mkData.Text) = True Then
        vData = CDate(Format(Trim(mkData.Text), "d/m/yy"))
        mkData.Text = DateAdd("d", -1, vData)
        btVoltarData.Enabled = False
        Verifica_Aberturas
        Verifica_Status_Caixa
        btVoltarData.Enabled = True
    Else
        MsgBox "Data inválida.", vbInformation, "Consulta de Caixa"
        mkData.SelLength = Len(mkData)
        mkData.SetFocus
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btImprimir_Click()
On Error GoTo Erro
    
    If SaldoCaixa.ListCount > 0 Then
        Dim vTotalLinhas As Integer
        If optImpressora(0).Value = 1 Then
            Dim cRet As String
            cRet = InputBox("Informe o tipo de impressora (1-NORMAL)(2-FISCAL) :", "Impressão do Fechamento de Caixa", "1")
            If cRet <> "1" And cRet <> "2" Then
               MsgBox "Não foi informado um valor válido", vbInformation
               Exit Sub
            End If

    
            If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
            
               Dim vPortaImpressora As String
               Dim ArvImpresso1, ArvImpresso2 As String
               
               vPortaImpressora = GetImpressoraCaixa2()
               
               If Len(Trim(vPortaImpressora)) > 0 And (Left(Trim(vPortaImpressora), 3) = "LPT") And cRet = "1" Then
                  Open Trim(vPortaImpressora) For Output As #1
               Else
                  Open "DinArquivImpresso.dai" For Output As #1
                  ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
               End If
               
     
               If SaldoCaixa.Visible = True Then
                    For vTotalLinhas = 0 To SaldoCaixa.ListCount
                         Print #1, SaldoCaixa.List(vTotalLinhas)
                    Next
               ElseIf VentasGeral.Visible = True Then
                    For vTotalLinhas = 0 To VentasGeral.ListCount
                         Print #1, VentasGeral.List(vTotalLinhas)
                    Next
               End If
               
               Close #1
               
               If Len(ArvImpresso1) > 0 Then
                    Open ArvImpresso1 For Input As #1
                         ArvImpresso2 = Input(LOF(1), #1)
                    Close
                    If cRet = "1" Then
                        IMPRESSORA.ShowPrinter
                        Printer.Print " "
                        Printer.Print " "
                        Printer.Print ArvImpresso2
                        Printer.EndDoc
                    Else
                        If Not ImprimirRelatorioGerencial(ArvImpresso2) Then
                            MsgBox "Não foi possível imprimir o relatório gerencial", vbInformation
                        End If
                    End If
               End If
               
               
            End If
        ElseIf optImpressora(1).Value = 1 Then
            
            Dim vCodcaixa As Integer
            Dim vNomecaixa As String
            Dim Arr As Variant
            Dim ArrDados As Variant
        
            Arr = Split(cbCaixas.Text, " - ", 2)
            vCodcaixa = CInt(Arr(0))
            vNomecaixa = CStr(Arr(1))
            dDaoDinnamusGeral.ExecutaSQL ("delete from ParRelatorios")
            
            
            
                For vTotalLinhas = 0 To SaldoCaixa.ListCount
                    If SaldoCaixa.List(vTotalLinhas) = "-----------------------------------------------" Then
                        '.AddNew
                        '!codigo = vTotalLinhas
                        '!partextoG = "----------------------------------------------------------------------------------------------------"
                        '!partexto2 = vCodcaixa
                        '.Update
                        dDaoDinnamusGeral.ExecutaSQL "insert into relatorios(Codigo,PartextoG,Partexto2) values (" & vTotalLinhas & ",'" & "----------------------------------------------------------------------------------------------------" & "','" & vCodcaixa & "')"
                        
                    ElseIf Trim(Left(SaldoCaixa.List(vTotalLinhas), 13)) = "QT DE VENDAS" Then
                        '.AddNew
                        '!codigo = vTotalLinhas
                        '!partextoG = "QT DE VENDAS"
                        '!partexto1 = Replace(Replace(SaldoCaixa.List(vTotalLinhas), "QT DE VENDAS", ""), " ", "")
                        '!partexto2 = vCodcaixa
                        '.Update
                        dDaoDinnamusGeral.ExecutaSQL "insert into relatorios(Codigo,PartextoG,Partexto1,Partexto2) values " & _
                        "(" & vTotalLinhas & ",'" & "QT DE VENDAS" & "','" & Replace(Replace(SaldoCaixa.List(vTotalLinhas), "QT DE VENDAS", ""), " ", "") & "','" & vCodcaixa & "')"
                    Else
                        On Error GoTo Campo_Nulo
                        ArrDados = Split(IIf(Len(Trim(SaldoCaixa.List(vTotalLinhas))) <= 0, "_", SaldoCaixa.List(vTotalLinhas)), "R$ ", 2)
                        If IsNull(ArrDados(1)) = True Then
                            '.AddNew
                            '!codigo = vTotalLinhas
                            '!partextoG = IIf(Len(SaldoCaixa.List(vTotalLinhas)) <= 0, " ", SaldoCaixa.List(vTotalLinhas))
                            '!partexto2 = vCodcaixa
                            '.Update
                             dDaoDinnamusGeral.ExecutaSQL "insert into relatorios(Codigo,PartextoG,Partexto2) values " & _
                             "(" & vTotalLinhas & ",'" & IIf(Len(SaldoCaixa.List(vTotalLinhas)) <= 0, " ", SaldoCaixa.List(vTotalLinhas)) & "','" & vCodcaixa & "')"
                        Else
                            If Len(Trim(ArrDados(0))) <= 0 And Len(Trim(ArrDados(1))) > 0 Then
                                '.AddNew
                                '!codigo = vTotalLinhas
                                '!partextoG = "R$ " & ArrDados(1)
                                '!partexto2 = vCodcaixa
                                '.Update
                                 dDaoDinnamusGeral.ExecutaSQL "insert into relatorios(Codigo,PartextoG,Partexto2) values " & _
                                 "(" & vTotalLinhas & ",'" & "R$ " & ArrDados(1) & "','" & vCodcaixa & "')"
                            Else
                                '.AddNew
                                '!codigo = vTotalLinhas
                                '!partextoG = IIf(IsNull(ArrDados(0)) = True Or Len(Trim(ArrDados(0))) <= 0, "    ", ArrDados(0))
                                '!partexto1 = "R$ " & ArrDados(1)
                                '!partexto2 = vCodcaixa
                                '.Update
                                dDaoDinnamusGeral.ExecutaSQL "insert into relatorios(Codigo,PartextoG,Partexto1,Partexto2) values " & _
                                "(" & vTotalLinhas & ",'" & IIf(IsNull(ArrDados(0)) = True Or Len(Trim(ArrDados(0))) <= 0, "    ", ArrDados(0)) & "','" & "R$ " & ArrDados(1) & "','" & vCodcaixa & "')"
                            End If
                        End If
    
                    End If
                Next

            
            LogarRelatorio ImpressaoA4

            ImpressaoA4.ReportFileName = "ResumoGeralCaixa.rpt"
            ImpressaoA4.SelectionFormula = "{dadosorc.recebido}='S' AND " & vControlesCXDiaCrystal & " AND {dadosorc.loja}=" & Form1.lojaAtual.Recordset!codigo
            ImpressaoA4.RetrieveDataFiles
            ImpressaoA4.WindowShowPrintSetupBtn = True
            ImpressaoA4.WindowState = crptMaximized
            ImpressaoA4.Action = 1
        End If
    
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
Campo_Nulo:
If Err.Number <> 9 Then
    MsgBox Err.Description & Err.Number
End If
Resume Next
End Sub

Private Sub fltCaixa_Click()
On Error GoTo Erro
If fltVendedor.Checked = True Then
    fltVendedor.Checked = False
    SaldoCaixa.Visible = True
    VentasGeral.Visible = False
Else
    fltCaixa.Checked = True
    SaldoCaixa.Visible = True
    VentasGeral.Visible = False
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub fltVendedor_Click()
On Error GoTo Erro
If fltCaixa.Checked = True Then
    fltCaixa.Checked = False
    SaldoCaixa.Visible = False
    VentasGeral.Visible = True
Else
    fltVendedor.Checked = True
    SaldoCaixa.Visible = False
    VentasGeral.Visible = True
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub optImpressora_Click(Index As Integer)
On Error GoTo Erro

If vContr = False Then
    vContr = True
    If Index = 0 Then
        optImpressora(1).Value = 0
        optImpressora(0).Value = 1
    Else
        optImpressora(0).Value = 0
        optImpressora(1).Value = 1
    End If
    vContr = False
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub optTipoResumo_Click(Index As Integer)
On Error GoTo Erro

    If optTipoResumo(0).Value = True Then
        cbCaixas.Clear
        PosicionaCampos True
    ElseIf optTipoResumo(1).Value = True Then
        cbCaixas.Clear
        PosicionaCampos False
    End If

Exit Sub
Erro:
MsgBox Err.Description
End Sub

Private Sub optTipoResumo_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo Erro

    If KeyAscii = 13 Then
        Verifica_Aberturas
        Verifica_Status_Caixa
        Verifica_Status_Atual_Caixa
        If optTipoResumo(1).Value = True Then
            mkData.SetFocus
            mkData.SelStart = 0
            mkData.SelLength = Len(mkData)
        ElseIf optTipoResumo(0).Value = True Then
            cbCaixas.SetFocus
            cbCaixas.SelStart = 0
            cbCaixas.SelLength = Len(cbCaixas)
        End If
    End If

Exit Sub
Erro:
MsgBox Err.Description
End Sub

Private Sub optTipoResumo_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyLeft Or KeyCode = vbKeyRight Then
        If optTipoResumo(0).Value = True Then
            PosicionaCampos True
        ElseIf optTipoResumo(1).Value = True Then
            PosicionaCampos False
        End If
    End If

Exit Sub
Erro:
MsgBox Err.Description
End Sub

Private Sub btImprimir_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub mkData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    If KeyCode = vbKeyDown Then
        btVoltarData_Click
    ElseIf KeyCode = vbKeyUp Then
        btPassarData_Click
    End If
    Atalhos KeyCode, Shift
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCaixas_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    If KeyCode = vbKeyDown Or KeyCode = vbKeyUp Then
        Verifica_Status_Caixa
        Verifica_Status_Atual_Caixa
    End If
    Atalhos KeyCode, Shift
    KeyCode = 0
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btVoltarData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    Atalhos KeyCode, Shift
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btPassarData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    Atalhos KeyCode, Shift
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub SaldoCaixa_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    Atalhos KeyCode, Shift
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub VentasGeral_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    Atalhos KeyCode, Shift
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


