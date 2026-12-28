VERSION 5.00
Begin VB.Form FR_FISCAL_iInterpretarAviso_ECF_Daruma 
   Caption         =   "Método iInterpretarAviso_ECF_Daruma"
   ClientHeight    =   1995
   ClientLeft      =   12225
   ClientTop       =   7185
   ClientWidth     =   5115
   LinkTopic       =   "Form1"
   ScaleHeight     =   1995
   ScaleWidth      =   5115
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   1320
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   2
      Top             =   1320
      Width           =   975
   End
   Begin VB.TextBox txt_cod_aviso 
      Height          =   405
      Left            =   240
      TabIndex        =   1
      Text            =   "1"
      Top             =   600
      Width           =   4575
   End
   Begin VB.Label Label1 
      Caption         =   "Entre com o codigo de Aviso:"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2775
   End
End
Attribute VB_Name = "FR_FISCAL_iInterpretarAviso_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
Dim Str_Msg_NumAviso As String

Str_Msg_NumAviso = Space(200)


iRetorno = eInterpretarAviso_ECF_Daruma(CInt(txt_cod_aviso), Str_Msg_NumAviso)
MsgBox (Str_Msg_NumAviso)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

