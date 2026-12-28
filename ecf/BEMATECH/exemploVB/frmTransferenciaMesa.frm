VERSION 5.00
Begin VB.Form frmTransferenciaMesa 
   Caption         =   "Transferência de Mesa"
   ClientHeight    =   1650
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3855
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1650
   ScaleWidth      =   3855
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2520
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1365
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   2295
      Begin VB.TextBox txtMesaDestino 
         Height          =   285
         Left            =   1560
         MaxLength       =   29
         TabIndex        =   1
         Text            =   "002"
         Top             =   840
         Width           =   495
      End
      Begin VB.TextBox txtMesaOrigem 
         Height          =   285
         Left            =   1560
         TabIndex        =   0
         Text            =   "001"
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Mesa de Origem:"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   420
         Width           =   1200
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Mesa de Destino:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   840
         Width           =   1245
      End
   End
End
Attribute VB_Name = "frmTransferenciaMesa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FIR_TransferenciaMesa(txtMesaOrigem, txtMesaDestino)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Transferência de Mesa")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmTransferenciaMesa)
End Sub


Private Sub txtMesaOrigem_GotFocus()
    Call DestacaTexto(txtMesaOrigem)

End Sub


Private Sub txtMesaDestino_GotFocus()
    Call DestacaTexto(txtMesaDestino)

End Sub




