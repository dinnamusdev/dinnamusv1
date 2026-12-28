VERSION 5.00
Begin VB.Form frmAbreComprovanteVinculadoMFD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Abertura do Comprovante não Fiscal Vinculado"
   ClientHeight    =   3270
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6810
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3270
   ScaleWidth      =   6810
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   5400
      TabIndex        =   13
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5400
      TabIndex        =   14
      Top             =   600
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   3135
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   5055
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   2
         Left            =   1800
         MaxLength       =   80
         TabIndex        =   6
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   1
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   4
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   0
         Left            =   1800
         MaxLength       =   29
         TabIndex        =   2
         Text            =   "Cartao"
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   5
         Left            =   1800
         MaxLength       =   80
         TabIndex        =   12
         Top             =   2640
         Width           =   3015
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   4
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   10
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   3
         Left            =   1800
         MaxLength       =   29
         TabIndex        =   8
         Top             =   1680
         Width           =   3015
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   1200
         Width           =   405
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Número do Cupom:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Top             =   720
         Width           =   1365
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Forma de Pagamento:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   1560
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Endereço:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   2640
         Width           =   735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nome:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   2160
         Width           =   465
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "CPF:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   1680
         Width           =   345
      End
   End
End
Attribute VB_Name = "frmAbreComprovanteVinculadoMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_AbreComprovanteNaoFiscalVinculadoMFD(Text1(0), Text1(2), Text1(1), Text1(3), Text1(4), Text1(5))
    Call VerificaRetornoImpressora("", "", "Abertura do Comprovante não Fiscal Vinculado")
    If Retorno = 0 Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmAbreComprovanteVinculadoMFD)
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    Call DestacaTexto(Text1(Index))
End Sub
