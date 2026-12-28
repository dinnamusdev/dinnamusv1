VERSION 5.00
Begin VB.Form frmRecebimentoNaoFiscalMFD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Recebimento não Fiscal"
   ClientHeight    =   2190
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3375
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   3375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3135
      Begin VB.TextBox txtIndice 
         Height          =   285
         Left            =   1800
         MaxLength       =   2
         TabIndex        =   2
         Text            =   "01"
         Top             =   360
         Width           =   375
      End
      Begin VB.TextBox txtValor 
         Height          =   285
         Left            =   1800
         TabIndex        =   4
         Text            =   "50,00"
         Top             =   840
         Width           =   1095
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   405
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2040
      TabIndex        =   6
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   720
      TabIndex        =   5
      Top             =   1680
      Width           =   1215
   End
End
Attribute VB_Name = "frmRecebimentoNaoFiscalMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_EfetuaRecebimentoNaoFiscalMFD(txtIndice, txtValor)
    Call VerificaRetornoImpressora("", "", "Recebimento não Fiscal")
    txtIndice.SetFocus
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmRecebimentoNaoFiscalMFD)
End Sub

Private Sub txtIndice_GotFocus()
    Call DestacaTexto(txtIndice)
End Sub

Private Sub txtValor_Gotfocus()
    Call DestacaTexto(txtValor)
End Sub
