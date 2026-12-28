VERSION 5.00
Begin VB.Form FR_FISCAL_eInterpretarErro_ECF_Daruma 
   Caption         =   "Método eInterpretarErro_ECF_Daruma"
   ClientHeight    =   1695
   ClientLeft      =   12225
   ClientTop       =   7185
   ClientWidth     =   4905
   LinkTopic       =   "Form1"
   ScaleHeight     =   1695
   ScaleWidth      =   4905
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   1080
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   2
      Top             =   1080
      Width           =   1095
   End
   Begin VB.TextBox txt_cod_erro 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Text            =   "1"
      Top             =   480
      Width           =   4575
   End
   Begin VB.Label Label1 
      Caption         =   "Entre com o codigo de Erro:"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2055
   End
End
Attribute VB_Name = "FR_FISCAL_eInterpretarErro_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim Str_Msg_NumErro As String

Str_Msg_NumErro = Space(200)


iRetorno = eInterpretarErro_ECF_Daruma(CInt(txt_cod_erro), Str_Msg_NumErro)
MsgBox (Str_Msg_NumErro)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


  
End Sub

Private Sub Command2_Click()
Unload Me

End Sub
