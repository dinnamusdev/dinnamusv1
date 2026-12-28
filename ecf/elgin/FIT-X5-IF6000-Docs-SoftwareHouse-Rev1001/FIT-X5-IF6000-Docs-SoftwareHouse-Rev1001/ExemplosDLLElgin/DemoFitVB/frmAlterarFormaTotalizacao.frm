VERSION 5.00
Begin VB.Form frmAlterarFormaTotalizacao 
   Caption         =   "Alterar forma de totalização"
   ClientHeight    =   2850
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5190
   LinkTopic       =   "Form1"
   ScaleHeight     =   2850
   ScaleWidth      =   5190
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3600
      TabIndex        =   7
      Top             =   2280
      Width           =   1335
   End
   Begin VB.CommandButton btnDefinir 
      Caption         =   "Definir"
      Height          =   375
      Left            =   1920
      TabIndex        =   6
      Top             =   2280
      Width           =   1335
   End
   Begin VB.CommandButton btnCapturar 
      Caption         =   "Capturar status"
      Height          =   375
      Left            =   240
      TabIndex        =   5
      Top             =   2280
      Width           =   1335
   End
   Begin VB.TextBox edtTotalizacaoAtual 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2400
      TabIndex        =   4
      Top             =   240
      Width           =   2535
   End
   Begin VB.Frame Frame1 
      Caption         =   "Forma de totalização"
      Height          =   735
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   4695
      Begin VB.OptionButton rbTruncamento 
         Caption         =   "Truncamento"
         Height          =   255
         Left            =   2640
         TabIndex        =   2
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton rbArredondamentoABNT 
         Caption         =   "Arredondamento ABNT"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   2055
      End
   End
   Begin VB.Label Label2 
      Caption         =   "* a forma de totalização só poderá ser definida em estado de intervenção técnica"
      Height          =   435
      Left            =   360
      TabIndex        =   8
      Top             =   1680
      Width           =   3930
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Forma atual de totalização:"
      Height          =   195
      Left            =   240
      TabIndex        =   3
      Top             =   360
      Width           =   1905
   End
End
Attribute VB_Name = "frmAlterarFormaTotalizacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturar_Click()
    Dim iRetorno As String
    Dim iFlag As Integer
    Dim strTotalizacaoAtual As String
    
    iRetorno = Elgin.CapturaFormaTotalizacao(iFlag)
    
    If (iFlag = 0) Then
        strTotalizacaoAtual = "Arredondamento"
    Else
        strTotalizacaoAtual = "Truncamento"
    End If
    
    edtTotalizacaoAtual.Text = strTotalizacaoAtual

End Sub

Private Sub btnDefinir_Click()
    Dim iRetorno As String
    Dim iFlag As Integer
    
    If (rbArredondamentoABNT.Value) Then
        iFlag = 0
    Else
        iFlag = 1
    End If
    
    iRetorno = Elgin.ProgramaTrucamentoArredondamento(iFlag)
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
   btnCapturar_Click
End Sub
