VERSION 5.00
Begin VB.Form frmFechaCupomResumido 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   2685
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5535
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2685
   ScaleWidth      =   5535
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4200
      TabIndex        =   4
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "O&K"
      Default         =   -1  'True
      Height          =   375
      Left            =   4200
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   2535
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   3855
      Begin VB.TextBox txtFormaPagto 
         Height          =   285
         Left            =   240
         MaxLength       =   16
         TabIndex        =   0
         Text            =   "Cartao"
         Top             =   480
         Width           =   3375
      End
      Begin VB.TextBox txtMensagem 
         Height          =   1125
         Left            =   240
         MaxLength       =   492
         MultiLine       =   -1  'True
         TabIndex        =   1
         Text            =   "frmFechaCupomResumido.frx":0000
         Top             =   1200
         Width           =   3375
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descrição da Forma de Pagamento:"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   2550
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mensagem Promocional:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   960
         Width           =   1740
      End
   End
End
Attribute VB_Name = "frmFechaCupomResumido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
  If frmFechaCupomResumido.Caption = "Fecha Cupom Resumido" Then
     Retorno = Bematech_FI_FechaCupomResumido(txtFormaPagto, txtMensagem)
     'Função que analisa o retorno da impressora
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
     If Retorno = 1 Then
         Unload Me
     End If
  Else
     Retorno = Bematech_FIR_FechaCupomResumidoRestaurante(txtFormaPagto, txtMensagem)
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
     If Retorno = 1 Then
         Unload Me
     End If
  End If
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmFechaCupomResumido)
End Sub

Private Sub txtFormaPagto_GotFocus()
    Call DestacaTexto(txtFormaPagto)
End Sub


Private Sub txtMensagem_GotFocus()
    Call DestacaTexto(txtMensagem)
End Sub
