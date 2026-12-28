VERSION 5.00
Begin VB.Form frmEstornoFormaPagamento 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Estorno de Formas de Pagamento"
   ClientHeight    =   2640
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4950
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2640
   ScaleWidth      =   4950
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "O&K"
      Default         =   -1  'True
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton cmdFechar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   4
      Top             =   600
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   2535
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   3375
      Begin VB.TextBox txtValor 
         Height          =   285
         Left            =   240
         TabIndex        =   2
         Top             =   2040
         Width           =   1455
      End
      Begin VB.TextBox txtFormaDestino 
         Height          =   285
         Left            =   240
         MaxLength       =   16
         TabIndex        =   1
         Top             =   1320
         Width           =   2895
      End
      Begin VB.TextBox txtFormaOrigem 
         Height          =   285
         Left            =   240
         MaxLength       =   16
         TabIndex        =   0
         Top             =   600
         Width           =   2895
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Valor a ser estornado:"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   1800
         Width           =   1545
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Acrescentar em qual forma?"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1080
         Width           =   1980
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Estornar de qual forma de pagamento?"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Width           =   2745
      End
   End
End
Attribute VB_Name = "frmEstornoFormaPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_EstornoFormasPagamento(txtFormaOrigem, txtFormaDestino, txtValor)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmEstornoFormaPagamento)
End Sub


Private Sub txtFormaDestino_GotFocus()
    Call DestacaTexto(txtFormaDestino)
End Sub



Private Sub txtFormaOrigem_GotFocus()
    Call DestacaTexto(txtFormaOrigem)
End Sub


Private Sub txtValor_GotFocus()
    Call DestacaTexto(txtValor)
End Sub
