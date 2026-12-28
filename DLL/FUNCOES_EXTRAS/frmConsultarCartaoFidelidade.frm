VERSION 5.00
Begin VB.Form frmConsultarPontuacao 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   10230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13845
   LinkTopic       =   "Form1"
   Picture         =   "frmConsultarCartaoFidelidade.frx":0000
   ScaleHeight     =   10230
   ScaleWidth      =   13845
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdFechar 
      Caption         =   "Fechar"
      Height          =   450
      Left            =   11340
      TabIndex        =   1
      Top             =   9765
      Width           =   1350
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "CARTÃO FIDELIDADE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   4410
      TabIndex        =   0
      Top             =   345
      Width           =   7485
   End
End
Attribute VB_Name = "frmConsultarPontuacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Unload Me
End Sub
