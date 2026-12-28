VERSION 5.00
Begin VB.Form frmAbreConferenciaMesa 
   Caption         =   "Abre a Conferência de Mesa"
   ClientHeight    =   1095
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3375
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1095
   ScaleWidth      =   3375
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   1695
      Begin VB.TextBox txtMesa 
         Height          =   285
         Left            =   810
         TabIndex        =   3
         Text            =   "001"
         Top             =   405
         Width           =   615
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Mesa:"
         Height          =   195
         Left            =   210
         TabIndex        =   4
         Top             =   465
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2040
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   2040
      TabIndex        =   0
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "frmAbreConferenciaMesa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FIR_AbreConferenciaMesa(txtMesa)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Abertura da Conferência de Mesa")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmAbreConferenciaMesa)
End Sub


Private Sub txtMesa_GotFocus()
    Call DestacaTexto(txtMesa)
End Sub
