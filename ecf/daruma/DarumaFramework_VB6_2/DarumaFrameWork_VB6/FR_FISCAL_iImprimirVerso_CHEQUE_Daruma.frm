VERSION 5.00
Begin VB.Form FR_FISCAL_iImprimirVerso_CHEQUE_Daruma 
   Caption         =   "Método iImprimirVerso_CHEQUE_Daruma"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5250
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   5250
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3840
      TabIndex        =   2
      Top             =   2400
      Width           =   1215
   End
   Begin VB.TextBox txt_msgcheque 
      Height          =   1095
      Left            =   120
      TabIndex        =   1
      Text            =   " impressão cheque DarumaFramework"
      Top             =   840
      Width           =   4935
   End
   Begin VB.Label Label1 
      Caption         =   "Digite a mensagem que sera impressa no verso do cheque:"
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   4695
   End
End
Attribute VB_Name = "FR_FISCAL_iImprimirVerso_CHEQUE_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me

End Sub

Private Sub Command2_Click()
Dim Str_TextoCheque As String

Str_TextoCheque = txt_msgcheque.Text

iRetorno = iImprimirVerso_CHEQUE_Daruma(Str_TextoCheque)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


End Sub

