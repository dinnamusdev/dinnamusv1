VERSION 5.00
Begin VB.Form frmAbreCupomRestaurante 
   Caption         =   "Abre Cupom na Impressora Restaurante"
   ClientHeight    =   2175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4335
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2175
   ScaleWidth      =   4335
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   1680
      TabIndex        =   2
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3000
      TabIndex        =   3
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1365
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   4095
      Begin VB.TextBox txtMesa 
         Height          =   285
         Left            =   960
         TabIndex        =   0
         Text            =   "001"
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txtCGC_CPF 
         Height          =   285
         Left            =   960
         MaxLength       =   29
         TabIndex        =   1
         Top             =   840
         Width           =   2895
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "CGC/CPF:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   840
         Width           =   750
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Mesa:"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   420
         Width           =   435
      End
   End
End
Attribute VB_Name = "frmAbreCupomRestaurante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FIR_AbreCupomRestaurante(txtMesa, txtCGC_CPF)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Abertura de Cupom")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmAbreCupomRestaurante)
End Sub


Private Sub txtMesa_GotFocus()
    Call DestacaTexto(txtMesa)

End Sub


Private Sub txtCGC_CPF_GotFocus()
    Call DestacaTexto(txtCGC_CPF)

End Sub


