VERSION 5.00
Begin VB.Form frmStatusDataHora 
   Caption         =   "Data e Hora"
   ClientHeight    =   1845
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3615
   LinkTopic       =   "Form1"
   ScaleHeight     =   1845
   ScaleWidth      =   3615
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2160
      TabIndex        =   5
      Top             =   1200
      Width           =   1335
   End
   Begin VB.CommandButton btnCapturar 
      Caption         =   "Capturar"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   1200
      Width           =   1335
   End
   Begin VB.TextBox edtHora 
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Top             =   240
      Width           =   735
   End
   Begin VB.TextBox edtData 
      Height          =   375
      Left            =   840
      TabIndex        =   2
      Top             =   240
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Hora:"
      Height          =   255
      Left            =   1920
      TabIndex        =   1
      Top             =   360
      Width           =   375
   End
   Begin VB.Label Label1 
      Caption         =   "Data:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   495
   End
End
Attribute VB_Name = "frmStatusDataHora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturar_Click()
    Dim iRetorno As String
    Dim strData As String
    Dim strHora As String
    strData = Space(6)
    strHora = Space(6)
    
    iRetorno = Elgin.CapturaDataHoraAtual(strData, strHora)
    edtData.Text = strData
    edtHora.Text = strHora
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
