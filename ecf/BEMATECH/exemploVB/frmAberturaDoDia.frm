VERSION 5.00
Begin VB.Form frmAberturaDoDia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Abertura do Dia"
   ClientHeight    =   1920
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1920
   ScaleWidth      =   3735
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   2280
      TabIndex        =   5
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   2280
      TabIndex        =   4
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox txtFormaPagamento 
      Height          =   315
      Left            =   240
      TabIndex        =   3
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox txtValor 
      Height          =   315
      Left            =   240
      TabIndex        =   1
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Forma de Pagamento:"
      Height          =   195
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   1560
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Valor:"
      Height          =   195
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   405
   End
End
Attribute VB_Name = "frmAberturaDoDia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdOK_Click()
  Retorno = Bematech_FI_AberturaDoDia(txtValor.Text, txtFormaPagamento.Text)
  Call VerificaRetornoImpressora("", "", "Abertura do Dia")
  Unload Me
End Sub

