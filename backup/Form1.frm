VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   4440
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6885
   LinkTopic       =   "Form1"
   ScaleHeight     =   4440
   ScaleWidth      =   6885
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtParametro 
      Height          =   645
      Left            =   1050
      TabIndex        =   4
      Top             =   45
      Width           =   2190
   End
   Begin VB.TextBox txtRetorno 
      Height          =   645
      Left            =   675
      TabIndex        =   2
      Top             =   3045
      Width           =   2190
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Checa"
      Height          =   930
      Left            =   660
      TabIndex        =   1
      Top             =   2025
      Width           =   2190
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cadastra"
      Height          =   945
      Left            =   645
      TabIndex        =   0
      Top             =   975
      Width           =   2220
   End
   Begin VB.Label Label2 
      Caption         =   "parametro"
      Height          =   225
      Left            =   0
      TabIndex        =   5
      Top             =   255
      Width           =   945
   End
   Begin VB.Label Label1 
      Caption         =   "ret"
      Height          =   225
      Left            =   150
      TabIndex        =   3
      Top             =   3300
      Width           =   480
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
        txtRetorno = ""
        txtRetorno = BioCadastra(txtParametro)
End Sub

Private Sub Command2_Click()
txtRetorno = ""
txtRetorno = BioValida(txtParametro)
End Sub

