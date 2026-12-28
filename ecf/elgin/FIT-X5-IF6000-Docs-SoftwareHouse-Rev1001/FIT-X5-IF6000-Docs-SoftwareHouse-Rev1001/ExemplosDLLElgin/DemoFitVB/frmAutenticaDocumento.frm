VERSION 5.00
Begin VB.Form frmAutenticaDocumento 
   Caption         =   "Autentica Documento"
   ClientHeight    =   2280
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5385
   LinkTopic       =   "Form1"
   ScaleHeight     =   2280
   ScaleWidth      =   5385
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cbSaltoLinhas 
      Height          =   315
      Left            =   1800
      TabIndex        =   5
      Top             =   360
      Width           =   615
   End
   Begin VB.TextBox edtTextoAutenticacao 
      Height          =   375
      Left            =   360
      MaxLength       =   50
      TabIndex        =   4
      Top             =   1080
      Width           =   4695
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3840
      TabIndex        =   3
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton btnAutenticar 
      Caption         =   "Autenticar"
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Texto autenticação:"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Salto de linha:"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   1095
   End
End
Attribute VB_Name = "frmAutenticaDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAutenticar_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.AutenticaDocumento(cbSaltoLinhas.Text, edtTextoAutenticacao.Text)
    
    TrataRetorno (iRetorno)
End Sub


Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    For i = 0 To 49
        cbSaltoLinhas.AddItem (CStr(i))
    Next
    cbSaltoLinhas.ListIndex = 0
End Sub
