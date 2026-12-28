VERSION 5.00
Begin VB.Form frmRecebimentoNaoFiscal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Recebimento não Fiscal"
   ClientHeight    =   2070
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6135
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2070
   ScaleWidth      =   6135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4800
      TabIndex        =   7
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4800
      TabIndex        =   8
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin VB.TextBox txtValor 
         Height          =   285
         Left            =   2160
         TabIndex        =   6
         Top             =   1320
         Width           =   1095
      End
      Begin VB.TextBox txtFormaPagto 
         Height          =   285
         Left            =   2160
         MaxLength       =   16
         TabIndex        =   5
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox txtDepartamento 
         Height          =   285
         Left            =   2160
         MaxLength       =   2
         TabIndex        =   4
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   1320
         Width           =   405
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Forma de Pagamento:"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   840
         Width           =   1560
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Índice do Totalizador: "
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmRecebimentoNaoFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    If txtFormaPagto = "" Then
    Retorno = Bematech_FI_RecebimentoNaoFiscal(txtDepartamento, txtValor, "")
    Else
    Retorno = Bematech_FI_RecebimentoNaoFiscal(txtDepartamento, txtValor, txtFormaPagto)
    End If
    
    Call VerificaRetornoImpressora("", "", "Recebimento não Fiscal")
    txtDepartamento.SetFocus
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmRecebimentoNaoFiscal)
    txtFormaPagto = Space(1)
    txtFormaPagto = ""
End Sub

Private Sub txtDepartamento_GotFocus()
    Call DestacaTexto(txtDepartamento)
End Sub

Private Sub txtFormaPagto_GotFocus()
    Call DestacaTexto(txtFormaPagto)
End Sub

Private Sub txtValor_Gotfocus()
    Call DestacaTexto(txtValor)
End Sub
