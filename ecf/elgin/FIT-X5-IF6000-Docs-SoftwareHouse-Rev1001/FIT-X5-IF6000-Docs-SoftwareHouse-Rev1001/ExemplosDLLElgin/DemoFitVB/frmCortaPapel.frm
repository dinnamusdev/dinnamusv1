VERSION 5.00
Begin VB.Form frmCortaPapel 
   Caption         =   "Corta Papel"
   ClientHeight    =   2100
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3030
   LinkTopic       =   "Form1"
   ScaleHeight     =   2100
   ScaleWidth      =   3030
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   1800
      TabIndex        =   4
      Top             =   1440
      Width           =   1095
   End
   Begin VB.CommandButton btnCortar 
      Caption         =   "Cortar"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo do Corte"
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2775
      Begin VB.OptionButton rbCorteParcial 
         Caption         =   "Parcial"
         Height          =   255
         Left            =   1560
         TabIndex        =   2
         Top             =   360
         Width           =   855
      End
      Begin VB.OptionButton rbCorteTotal 
         Caption         =   "Total"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmCortaPapel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCortar_Click()
    Dim iRetorno As Integer
    Dim iTipoCorte As Integer
    
    iTipoCorte = 0
    
    If (rbCorteParcial.Value) Then
        iTipoCorte = 1
    End If
    
    iRetorno = Elgin.AcionaGilhotina(iTipoCorte)
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
