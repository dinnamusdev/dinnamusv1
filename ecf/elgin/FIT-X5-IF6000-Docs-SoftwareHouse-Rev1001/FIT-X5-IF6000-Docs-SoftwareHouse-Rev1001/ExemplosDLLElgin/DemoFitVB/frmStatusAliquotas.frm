VERSION 5.00
Begin VB.Form frmStatusAliquotas 
   Caption         =   "Status Aliquotas"
   ClientHeight    =   4680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7695
   LinkTopic       =   "Form1"
   ScaleHeight     =   4680
   ScaleWidth      =   7695
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtAliquotas 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   3375
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   240
      Width           =   7095
   End
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   2040
      TabIndex        =   1
      Top             =   3960
      Width           =   1575
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3840
      TabIndex        =   0
      Top             =   3960
      Width           =   1575
   End
End
Attribute VB_Name = "frmStatusAliquotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim strAliquotas As String
    Dim iRetorno As Integer
    
    strAliquotas = Space(328)
    iRetorno = Elgin.VerificaStatusAliquotas(strAliquotas)
    
    edtAliquotas = strAliquotas
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
