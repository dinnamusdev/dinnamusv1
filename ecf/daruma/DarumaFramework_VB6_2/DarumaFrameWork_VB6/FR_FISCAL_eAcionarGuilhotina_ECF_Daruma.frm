VERSION 5.00
Begin VB.Form FR_FISCAL_eAcionarGuilhotina_ECF_Daruma 
   Caption         =   "Método eAcionarGuilhotina_ECF_Daruma"
   ClientHeight    =   2160
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5310
   LinkTopic       =   "FR_FISCAL_eAcionarGuilhotina_ECF_Daruma"
   ScaleHeight     =   2160
   ScaleWidth      =   5310
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   2880
      TabIndex        =   4
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton Cmd_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   1440
      TabIndex        =   3
      Top             =   1440
      Width           =   1215
   End
   Begin VB.OptionButton RB_CorteTotal 
      Caption         =   "Corte Total"
      Height          =   495
      Left            =   3360
      TabIndex        =   2
      Top             =   600
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.OptionButton RB_CorteParcial 
      Caption         =   "Corte Parcial"
      Height          =   495
      Left            =   840
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Escolha o Tipo de Corte:"
      Height          =   1095
      Left            =   480
      TabIndex        =   0
      Top             =   240
      Width           =   4455
   End
End
Attribute VB_Name = "FR_FISCAL_eAcionarGuilhotina_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Cmd_Enviar_Click()
 If (RB_CorteParcial.Value = True) Then

            iRetorno = eAcionarGuilhotina_ECF_Daruma("1")
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        ElseIf (RB_CorteTotal.Value = True) Then

            iRetorno = eAcionarGuilhotina_ECF_Daruma("0")
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        End If
End Sub

