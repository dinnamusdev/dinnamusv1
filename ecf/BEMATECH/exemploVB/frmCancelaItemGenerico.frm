VERSION 5.00
Begin VB.Form frmCancelaItemGenerico 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cancelamento de Item Genérico"
   ClientHeight    =   1410
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3990
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1410
   ScaleWidth      =   3990
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2640
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2640
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2295
      Begin VB.TextBox txtItem 
         Height          =   285
         Left            =   1440
         TabIndex        =   0
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Número do Item:"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   1170
      End
   End
End
Attribute VB_Name = "frmCancelaItemGenerico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_CancelaItemGenerico(txtItem)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmCancelaItemGenerico)
End Sub


Private Sub txtItem_GotFocus()
    Call DestacaTexto(txtItem)
End Sub
