VERSION 5.00
Begin VB.Form FR_FISCAL_iCFEncerrar_ECF_Daruma 
   Caption         =   "FR_FISCAL_iCFEncerrar_ECF_Daruma"
   ClientHeight    =   2160
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6480
   LinkTopic       =   "FR_FISCAL_iCFEncerrar_ECF_Daruma"
   ScaleHeight     =   2160
   ScaleWidth      =   6480
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_CupomAdicional 
      Height          =   285
      Left            =   1920
      TabIndex        =   3
      Text            =   "0"
      Top             =   120
      Width           =   1935
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4800
      TabIndex        =   2
      Top             =   1560
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   1560
      Width           =   1455
   End
   Begin VB.TextBox TB_Msg_Promocional 
      Height          =   1005
      Left            =   1920
      MultiLine       =   -1  'True
      TabIndex        =   0
      Text            =   "FR_FISCAL_iCFEncerrar_ECF_Daruma.frx":0000
      Top             =   480
      Width           =   3015
   End
   Begin VB.Label Label1 
      Caption         =   "Cupom Adicional:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Mensagem Promocional:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   480
      Width           =   1815
   End
End
Attribute VB_Name = "FR_FISCAL_iCFEncerrar_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
Dim Str_CupomAdicional, Str_Mensagem As String

        Str_CupomAdicional = TB_CupomAdicional.Text
        Str_Mensagem = TB_Msg_Promocional.Text

        iRetorno = iCFEncerrar_ECF_Daruma(Str_CupomAdicional, Str_Mensagem)
        DarumaFramework_Mostrar_Retorno_ECF

End Sub
