VERSION 5.00
Begin VB.Form frmEfetuaFormaPagamento 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Efetua a Forma de Pagamento"
   ClientHeight    =   2550
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4830
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2550
   ScaleWidth      =   4830
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdFechar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   3480
      TabIndex        =   8
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3480
      TabIndex        =   7
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   3135
      Begin VB.TextBox txtParcelas 
         Height          =   285
         Left            =   240
         MaxLength       =   2
         TabIndex        =   6
         Top             =   1920
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox txtValorPago 
         Height          =   285
         Left            =   240
         TabIndex        =   4
         Top             =   1200
         Width           =   1935
      End
      Begin VB.TextBox txtFormaPagto 
         Height          =   285
         Left            =   240
         MaxLength       =   16
         TabIndex        =   2
         Top             =   480
         Width           =   2655
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Parcelas:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1680
         Width           =   660
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Valor pago:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   960
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descrição da forma de pagamento:"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   2490
      End
   End
End
Attribute VB_Name = "frmEfetuaFormaPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    'Use essa função para efetuar a forma de pagamento
    'usando a descrição opcional para a forma de pafto
    
    'Retorno = Bematech_FI_EfetuaFormaPagamentoDescricaoForma(txtFormaPagto, txtValorPago, "Descricao Opcional ")
    
    If Me.Tag = "FormaPagtoMFD" Then
        Retorno = Bematech_FI_EfetuaFormaPagamentoMFD(txtFormaPagto, txtValorPago, txtParcelas, "")
    Else
        Retorno = Bematech_FI_EfetuaFormaPagamento(txtFormaPagto, txtValorPago)
        'Retorno = Bematech_FI_EfetuaFormaPagamentoDescricaoForma(txtFormaPagto, txtValorPago, "Teste")
    End If
    
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Forma de Pagamento")
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmEfetuaFormaPagamento)
End Sub

Private Sub txtFormaPagto_GotFocus()
    Call DestacaTexto(txtFormaPagto)
End Sub

Private Sub txtParcelas_GotFocus()
    Call DestacaTexto(txtParcelas)
End Sub

Private Sub txtValorPago_GotFocus()
    Call DestacaTexto(txtValorPago)
End Sub
