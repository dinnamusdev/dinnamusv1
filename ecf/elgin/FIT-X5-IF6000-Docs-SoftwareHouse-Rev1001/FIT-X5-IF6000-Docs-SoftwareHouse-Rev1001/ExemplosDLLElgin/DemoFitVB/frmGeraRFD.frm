VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmGeraRFD 
   Caption         =   "Gera RFD (Ato COTEP1704)"
   ClientHeight    =   3225
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4335
   LinkTopic       =   "Form1"
   ScaleHeight     =   3225
   ScaleWidth      =   4335
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2880
      TabIndex        =   9
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton btnIniciar 
      Caption         =   "Iniciar"
      Height          =   375
      Left            =   240
      TabIndex        =   8
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Selecione a faixa de Reduções Z"
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4095
      Begin VB.TextBox edtCRZFinal 
         Height          =   375
         Left            =   1200
         TabIndex        =   4
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox edtCRZInicial 
         Height          =   375
         Left            =   1200
         TabIndex        =   3
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label2 
         Caption         =   "CRZ Final:"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "CRZ Inicial:"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   480
         Width           =   975
      End
   End
   Begin MSComctlLib.ProgressBar pgbBarraProgresso 
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   1920
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   661
      _Version        =   393216
      BorderStyle     =   1
      Appearance      =   0
      Min             =   1e-4
      Scrolling       =   1
   End
   Begin VB.Label lblPorcentagem 
      AutoSize        =   -1  'True
      Caption         =   "0%"
      Height          =   195
      Left            =   2040
      TabIndex        =   7
      Top             =   2280
      Width           =   210
   End
   Begin VB.Label Label3 
      Caption         =   "Progresso:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   1680
      Width           =   855
   End
End
Attribute VB_Name = "frmGeraRFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnIniciar_Click()
    Dim iRetorno As Integer
    Dim strCRZ As String
    Dim strCRZIncial As String
    Dim strCRZFinal As String
    Dim iNumCRZ As Integer
    Dim dProgresso As Double
    
    MousePointer = vbArrowHourglass
    
    strCRZIncial = edtCRZInicial.Text
    strCRZFinal = edtCRZFinal.Text
    strCRZ = strCRZIncial
    
    iNumCRZ = Int(strCRZFinal - strCRZIncial)
    pgbBarraProgresso.Max = iNumCRZ + 1
    
    dProgresso = 0
    pgbBarraProgresso.Value = 0.01
    lblPorcentagem = Str(dProgresso) & "%"
    
    Do
        iRetorno = Elgin.GeraRFD(strCRZ)
        
        lblPorcentagem = Str(100 / (dProgresso + 1)) & "%"
        pgbBarraProgresso.Value = dProgresso
        dProgresso = dProgresso + 1
        If (iRetorno <> 1) Then
          pgbBarraProgresso.Value = "0"
          lblPorcentagem = "0%"
          Exit Do
        End If
        
        strCRZ = strCRZ + 1
          
    Loop While strCRZ <= strCRZFinal
    If (iRetorno = 1) Then
         lblPorcentagem = "100%"
    End If
    MousePointer = vbArrow
    
    TrataRetorno (iRetorno)
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
