VERSION 5.00
Begin VB.Form frmCadastrarAliquota 
   Caption         =   "Definir Aliquota"
   ClientHeight    =   2520
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   2520
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2640
      TabIndex        =   6
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton btnDefinir 
      Caption         =   "Definir"
      Height          =   375
      Left            =   600
      TabIndex        =   5
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox edtPercentual 
      Height          =   375
      Left            =   2160
      TabIndex        =   4
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo"
      Height          =   615
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4095
      Begin VB.OptionButton rbISSQN 
         Caption         =   "ISSQN"
         Height          =   255
         Left            =   2640
         TabIndex        =   2
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton rbICMS 
         Caption         =   "ICMS"
         Height          =   255
         Left            =   360
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.Label Label2 
      Caption         =   "Percentual da alíquota:"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   1200
      Width           =   1695
   End
End
Attribute VB_Name = "frmCadastrarAliquota"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnDefinir_Click()
    Dim iRetorno As Integer
    Dim iTipo As Integer
    Dim strPercentual As String
    
    strPercentual = edtPercentual.Text
    If (rbICMS.Value) Then
        iTipo = 0
    Else
        iTipo = 1
    End If
    
    iRetorno = Elgin.ProgramaAliquota(strPercentual, iTipo)
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
