VERSION 5.00
Begin VB.Form FR_FISCAL_iInterpretarRetorno_ECF_Daruma 
   Caption         =   "Método iInterpretarRetorno_ECF_Daruma"
   ClientHeight    =   1695
   ClientLeft      =   11865
   ClientTop       =   7185
   ClientWidth     =   5310
   LinkTopic       =   "Form1"
   ScaleHeight     =   1695
   ScaleWidth      =   5310
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3840
      TabIndex        =   3
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   2
      Top             =   1080
      Width           =   1215
   End
   Begin VB.TextBox num_ret 
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Text            =   "-12"
      Top             =   480
      Width           =   4815
   End
   Begin VB.Label Label1 
      Caption         =   "Entre com o número do retorno:"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2415
   End
End
Attribute VB_Name = "FR_FISCAL_iInterpretarRetorno_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim str_msgretorno As String
Dim inte_cod As Integer

str_msgretorno = Space(200)


inte_cod = CInt(num_ret.Text)


iRetorno = eInterpretarRetorno_ECF_Daruma(inte_cod, str_msgretorno)
MsgBox (str_msgretorno)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub Command2_Click()
Unload Me
End Sub
