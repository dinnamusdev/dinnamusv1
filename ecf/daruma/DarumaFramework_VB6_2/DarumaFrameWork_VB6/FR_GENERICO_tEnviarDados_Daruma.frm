VERSION 5.00
Begin VB.Form FR_GENERICO_tEnviarDados_Daruma 
   Caption         =   "Método tEnviarDados_Daruma"
   ClientHeight    =   3450
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6060
   LinkTopic       =   "Form1"
   ScaleHeight     =   3450
   ScaleWidth      =   6060
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   4680
      TabIndex        =   5
      Top             =   2880
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   3120
      TabIndex        =   4
      Top             =   2880
      Width           =   1215
   End
   Begin VB.TextBox txt_tam 
      Height          =   495
      Left            =   2400
      TabIndex        =   3
      Top             =   2040
      Width           =   3015
   End
   Begin VB.TextBox txt_bytes 
      Height          =   1455
      Left            =   2400
      TabIndex        =   1
      Top             =   240
      Width           =   2895
   End
   Begin VB.Label Label2 
      Caption         =   "Tamanho dos Bytes:"
      Height          =   495
      Left            =   240
      TabIndex        =   2
      Top             =   2040
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Bytes a Enviar:"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "FR_GENERICO_tEnviarDados_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

Dim iRetorno, tam_bytes As Integer
Dim bytes As String

tam_bytes = CInt(txt_tam.Text)

bytes = txt_bytes.Text

iRetorno = tEnviarDados_Daruma(bytes, tam_bytes)

If (iRetorno <> 1) Then

MsgBox ("Erro de ao executar função, Erro = " + CStr(iRetorno))

Else

MsgBox ("Executado com Sucesso!")

End If
End Sub

Private Sub Command2_Click()
Unload Me
End Sub
