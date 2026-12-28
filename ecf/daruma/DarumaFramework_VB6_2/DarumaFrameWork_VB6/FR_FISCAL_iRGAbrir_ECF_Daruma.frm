VERSION 5.00
Begin VB.Form FR_FISCAL_iRGAbrir_ECF_Daruma 
   Caption         =   "Método iRGAbrir_ECF_Daruma"
   ClientHeight    =   1230
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6570
   LinkTopic       =   "FR_FISCAL_iRGAbrir_ECF_Daruma"
   ScaleHeight     =   1230
   ScaleWidth      =   6570
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4800
      TabIndex        =   2
      Top             =   720
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   720
      Width           =   1455
   End
   Begin VB.TextBox TB_Nome_Relatorio_Gerencial 
      Height          =   375
      Left            =   2400
      TabIndex        =   0
      Text            =   "Conferência de Mesa"
      Top             =   120
      Width           =   3855
   End
   Begin VB.Label Label3 
      Caption         =   "Nome do Relatorio Gerencial:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   2295
   End
End
Attribute VB_Name = "FR_FISCAL_iRGAbrir_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Nome_Relatorio_Gerencial As String

        Str_Nome_Relatorio_Gerencial = TB_Nome_Relatorio_Gerencial.Text

        If Str_Nome_Relatorio_Gerencial <> "" Then
            iRetorno = iRGAbrir_ECF_Daruma(Str_Nome_Relatorio_Gerencial)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
            iRetorno = iRGAbrir_ECF_Daruma(" ")
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        End If
        
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

