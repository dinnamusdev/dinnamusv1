VERSION 5.00
Begin VB.Form frmAbreComprovanteVinculado 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Abre Comprovante não Fiscal Vinculado"
   ClientHeight    =   2160
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6255
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2160
   ScaleWidth      =   6255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   1875
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   4575
      Begin VB.TextBox txtCupom 
         Height          =   285
         Left            =   1920
         MaxLength       =   6
         TabIndex        =   4
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtFormaPagto 
         Height          =   285
         Left            =   1920
         MaxLength       =   16
         TabIndex        =   3
         Top             =   360
         Width           =   2535
      End
      Begin VB.TextBox txtValor 
         Height          =   285
         Left            =   1920
         TabIndex        =   5
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Número do Cupom:"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   1365
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Forma de Pagamento:"
         Height          =   195
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Width           =   1560
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   1320
         Width           =   405
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4920
      TabIndex        =   6
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4920
      TabIndex        =   7
      Top             =   720
      Width           =   1215
   End
End
Attribute VB_Name = "frmAbreComprovanteVinculado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_AbreComprovanteNaoFiscalVinculado(txtFormaPagto, txtValor, txtCupom)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Abertura do Comprovante Não Fiscal Vinculado")
    If Retorno = 1 Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmAbreComprovanteVinculado)
End Sub


Private Sub txtCupom_GotFocus()
    Call DestacaTexto(txtCupom)

End Sub


Private Sub txtFormaPagto_GotFocus()
    Call DestacaTexto(txtFormaPagto)

End Sub


Private Sub txtValor_GotFocus()
    Call DestacaTexto(txtValor)
End Sub
