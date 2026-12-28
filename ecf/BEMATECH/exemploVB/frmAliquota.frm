VERSION 5.00
Begin VB.Form frmAliquota 
   Caption         =   "Programação de Alíquotas"
   ClientHeight    =   1365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3600
   LinkTopic       =   "Form7"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1365
   ScaleWidth      =   3600
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdFechar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   2280
      TabIndex        =   6
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2280
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2055
      Begin VB.OptionButton Option2 
         Caption         =   "ISS"
         Height          =   255
         Left            =   1080
         TabIndex        =   4
         Top             =   720
         Width           =   855
      End
      Begin VB.OptionButton Option1 
         Caption         =   "ICMS"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   720
         Value           =   -1  'True
         Width           =   735
      End
      Begin VB.TextBox txtAliquota 
         Height          =   285
         Left            =   1005
         MaxLength       =   4
         TabIndex        =   2
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Alíquota:"
         Height          =   195
         Left            =   285
         TabIndex        =   1
         Top             =   315
         Width           =   645
      End
   End
End
Attribute VB_Name = "frmAliquota"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim SituacaoTributaria As String


Private Sub cmdOK_Click()
    If Option1.Value = True Then
        SituacaoTributaria = "0"
    Else
        SituacaoTributaria = "1"
    End If
    
    Retorno = Bematech_FI_ProgramaAliquota(txtAliquota, SituacaoTributaria)
    Call VerificaRetornoImpressora("", "", "Programação de Alíquotas")

    txtAliquota.Text = ""
    txtAliquota.SetFocus
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmAliquota)
End Sub

Private Sub txtAliquota_GotFocus()
    Call DestacaTexto(txtAliquota)
End Sub
