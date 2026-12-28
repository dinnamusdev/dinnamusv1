VERSION 5.00
Begin VB.Form FR_FISCAL_iMFLerSerial_ECF_Daruma 
   Caption         =   "FR_FISCAL_iMFLerSerial_ECF_Daruma"
   ClientHeight    =   1725
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5055
   LinkTopic       =   "FR_FISCAL_iMFLerSerial_ECF_Daruma"
   ScaleHeight     =   1725
   ScaleWidth      =   5055
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Parametro_Inicial 
      Height          =   375
      Left            =   1440
      TabIndex        =   3
      Text            =   "ddMMaaaa"
      Top             =   120
      Width           =   2055
   End
   Begin VB.TextBox TB_Parametro_Final 
      Height          =   375
      Left            =   1440
      TabIndex        =   2
      Text            =   "ddMMaaaa"
      Top             =   600
      Width           =   2055
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1920
      TabIndex        =   1
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3480
      TabIndex        =   0
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Parâmetro Inicial:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Parâmetro Final:"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   600
      Width           =   1335
   End
End
Attribute VB_Name = "FR_FISCAL_iMFLerSerial_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_Parametro_Inicial, Str_Parametro_Final As String

        Str_Parametro_Inicial = TB_Parametro_Inicial.Text
        Str_Parametro_Final = TB_Parametro_Final.Text

        iRetorno = iMFLerSerial_ECF_Daruma(Str_Parametro_Inicial, Str_Parametro_Final)
        DarumaFramework_Mostrar_Retorno_ECF
End Sub
