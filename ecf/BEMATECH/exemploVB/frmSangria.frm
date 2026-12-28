VERSION 5.00
Begin VB.Form frmSangria 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Sangria"
   ClientHeight    =   1530
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3750
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1530
   ScaleWidth      =   3750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2400
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2400
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Valor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   2055
      Begin VB.TextBox txtValor 
         Height          =   285
         Left            =   240
         TabIndex        =   0
         Top             =   480
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmSangria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_Sangria(txtValor)
    Call VerificaRetornoImpressora("", "", "Sangria")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmSangria)
End Sub

Private Sub txtValor_GotFocus()
    Call DestacaTexto(txtValor)
End Sub
