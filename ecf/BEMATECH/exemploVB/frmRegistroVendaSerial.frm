VERSION 5.00
Begin VB.Form frmRegistroVendaSerial 
   Caption         =   "Registros de Venda da Mesa pela Serial"
   ClientHeight    =   1290
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4110
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1290
   ScaleWidth      =   4110
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1005
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2415
      Begin VB.TextBox txtMesa 
         Height          =   285
         Left            =   1200
         TabIndex        =   0
         Text            =   "001"
         Top             =   420
         Width           =   495
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Mesa:"
         Height          =   195
         Left            =   600
         TabIndex        =   4
         Top             =   465
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2760
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmRegistroVendaSerial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    Retorno = Bematech_FIR_RegistroVendaSerial(txtMesa)
    Call VerificaRetornoImpressora("", "", "Leitura pela Serial de Mesas Abertas ")
    
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmRegistroVendaSerial)
End Sub


Private Sub txtMesa_GotFocus()
    Call DestacaTexto(txtMesa)
End Sub

