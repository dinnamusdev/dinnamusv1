VERSION 5.00
Begin VB.Form frmTerminaFechamentoCupom 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Termina o Fechamento do Cupom"
   ClientHeight    =   2325
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2325
   ScaleWidth      =   5655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4320
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Mensagem Promocional"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   3975
      Begin VB.TextBox txtMensagem 
         Height          =   1455
         Left            =   120
         MaxLength       =   492
         MultiLine       =   -1  'True
         TabIndex        =   0
         Top             =   360
         Width           =   3735
      End
   End
End
Attribute VB_Name = "frmTerminaFechamentoCupom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    If Me.Tag = "FECHAMENTO RECEBIMENTO MFD" Then
        Retorno = Bematech_FI_FechaRecebimentoNaoFiscalMFD(txtMensagem)
        Call VerificaRetornoImpressora("", "", "Fechamento do Recebimento não Fiscal")
    Else
        Retorno = Bematech_FI_TerminaFechamentoCupom(txtMensagem)
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
    End If
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmTerminaFechamentoCupom)
End Sub

Private Sub txtMensagem_GotFocus()
    Call DestacaTexto(txtMensagem)
End Sub
