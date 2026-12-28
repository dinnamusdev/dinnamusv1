VERSION 5.00
Begin VB.Form frmAbreCupomMFD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Abertura do Cupom"
   ClientHeight    =   2520
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   4695
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   4455
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   0
         Left            =   1080
         MaxLength       =   29
         TabIndex        =   2
         Text            =   "123456780"
         Top             =   360
         Width           =   3135
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   1
         Left            =   1080
         MaxLength       =   30
         TabIndex        =   4
         Text            =   "Nome do cliente"
         Top             =   840
         Width           =   3135
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   2
         Left            =   1080
         MaxLength       =   80
         TabIndex        =   6
         Text            =   "Endereço do cliente"
         Top             =   1320
         Width           =   3135
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "CPF:"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   345
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nome:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   465
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Endereço:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1320
         Width           =   735
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3360
      TabIndex        =   8
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2040
      TabIndex        =   7
      Top             =   2040
      Width           =   1215
   End
End
Attribute VB_Name = "frmAbreCupomMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    If Me.Tag = "CancelaCupomMFD" Then
        Retorno = Bematech_FI_CancelaCupomMFD(Text1(0), Text1(1), Text1(2))
        Call VerificaRetornoImpressora("", "", "Cancelamento de Cupom")
    
    ElseIf Me.Tag = "RECEB NAO FISCAL MFD" Then
        Retorno = Bematech_FI_AbreRecebimentoNaoFiscalMFD(Text1(0), Text1(1), Text1(2))
        Call VerificaRetornoImpressora("", "", "Recebimento não Fiscal")
    
    ElseIf Me.Tag = "CANC RECEB NAO FISCAL MFD" Then
        Retorno = Bematech_FI_CancelaRecebimentoNaoFiscalMFD(Text1(0), Text1(1), Text1(2))
        Call VerificaRetornoImpressora("", "", "Cancelamento do Recebimento não Fiscal")
    
    ElseIf Me.Tag = "ESTORNO VINCULADO MFD" Then
        Retorno = Bematech_FI_EstornoNaoFiscalVinculadoMFD(Text1(0), Text1(1), Text1(2))
        Call VerificaRetornoImpressora("", "", "Abertura do Comprovante não Fiscal Vinculado")
    
    Else
        Retorno = Bematech_FI_AbreCupomMFD(Text1(0), Text1(1), Text1(2))
        Call VerificaRetornoImpressora("", "", "Abertura de Cupom")
    End If
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmAbreCupomMFD)
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    Call DestacaTexto(Text1(Index))
End Sub
