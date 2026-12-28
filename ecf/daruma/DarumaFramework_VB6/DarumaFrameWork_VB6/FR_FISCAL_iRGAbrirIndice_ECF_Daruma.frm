VERSION 5.00
Begin VB.Form FR_FISCAL_iRGAbrirIndice_ECF_Daruma 
   Caption         =   "FR_FISCAL_iRGAbrirIndice_ECF_Daruma"
   ClientHeight    =   1125
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3690
   LinkTopic       =   "FR_FISCAL_iRGAbrirIndice_ECF_Daruma"
   ScaleHeight     =   1125
   ScaleWidth      =   3690
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   2160
      TabIndex        =   2
      Top             =   720
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   480
      TabIndex        =   1
      Top             =   720
      Width           =   1455
   End
   Begin VB.TextBox TB_Indice_Relatorio_Gerencial 
      Height          =   375
      Left            =   2400
      TabIndex        =   0
      Text            =   "01"
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Nome do Relatorio Gerencial:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   2295
   End
End
Attribute VB_Name = "FR_FISCAL_iRGAbrirIndice_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Int_Indice_Relatorio_Gerencial As Integer

        Int_Indice_Relatorio_Gerencial = TB_Indice_Relatorio_Gerencial.Text
        iRetorno = iRGAbrirIndice_ECF_Daruma(Int_Indice_Relatorio_Gerencial)
        DarumaFramework_Mostrar_Retorno_ECF
End Sub
