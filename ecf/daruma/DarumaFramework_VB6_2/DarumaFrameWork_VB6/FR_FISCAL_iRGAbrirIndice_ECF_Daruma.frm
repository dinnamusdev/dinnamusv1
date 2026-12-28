VERSION 5.00
Begin VB.Form FR_FISCAL_iRGAbrirIndice_ECF_Daruma 
   Caption         =   "Método iRGAbrirIndice_ECF_Daruma"
   ClientHeight    =   1440
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4875
   LinkTopic       =   "FR_FISCAL_iRGAbrirIndice_ECF_Daruma"
   ScaleHeight     =   1440
   ScaleWidth      =   4875
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3240
      TabIndex        =   2
      Top             =   840
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1680
      TabIndex        =   1
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox TB_Indice_Relatorio_Gerencial 
      Height          =   375
      Left            =   2400
      TabIndex        =   0
      Text            =   "01"
      Top             =   240
      Width           =   2295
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
Dim Int_Indice_Relatorio_Gerencial As Long
        
        Int_Indice_Relatorio_Gerencial = TB_Indice_Relatorio_Gerencial.Text
        iRetorno = iRGAbrirIndice_ECF_Daruma(Int_Indice_Relatorio_Gerencial)
        DarumaFramework_Mostrar_Retorno_ECF (iRetono)

End Sub

