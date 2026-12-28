VERSION 5.00
Begin VB.Form frmSuprimento 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Suprimento"
   ClientHeight    =   1935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   5655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4320
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   240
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
      Height          =   1635
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   3975
      Begin VB.TextBox txtFormaPagto 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   960
         Width           =   2055
      End
      Begin VB.TextBox txtValor 
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Forma de Pagamento:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   960
         Width           =   1560
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   480
         Width           =   405
      End
   End
End
Attribute VB_Name = "frmSuprimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    Retorno = Bematech_FI_Suprimento(txtValor, txtFormaPagto)
    Call VerificaRetornoImpressora("", "", frmSuprimento.Caption)
   
    If Retorno = 1 Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmSuprimento)
End Sub

Private Sub txtFormaPagto_GotFocus()
    Call DestacaTexto(txtFormaPagto)
End Sub

Private Sub txtValor_GotFocus()
    Call DestacaTexto(txtValor)
End Sub
