VERSION 5.00
Begin VB.Form frmCGC_CPF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "CGC/CPF do Cliente"
   ClientHeight    =   1695
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4320
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1695
   ScaleWidth      =   4320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "CGC/CPF"
      Height          =   855
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   4095
      Begin VB.TextBox txtCGC_CPF 
         Height          =   285
         Left            =   120
         MaxLength       =   29
         TabIndex        =   0
         Top             =   360
         Width           =   3855
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3000
      TabIndex        =   2
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   1680
      TabIndex        =   1
      Top             =   1200
      Width           =   1215
   End
End
Attribute VB_Name = "frmCGC_CPF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_AbreCupom(txtCGC_CPF.Text)

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmCGC_CPF)
End Sub


Private Sub txtCGC_CPF_GotFocus()
    Call DestacaTexto(txtCGC_CPF)
End Sub
