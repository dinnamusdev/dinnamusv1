VERSION 5.00
Begin VB.Form FR_FISCAL_regSintegra_ECF_Daruma 
   Caption         =   "Método regSintegra_ECF_Daruma"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   2520
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3480
      TabIndex        =   4
      Top             =   2640
      Width           =   975
   End
   Begin VB.TextBox txt_valor 
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Text            =   "São Paulo"
      Top             =   1680
      Width           =   2055
   End
   Begin VB.TextBox txt_nome 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Text            =   "Municipio"
      Top             =   600
      Width           =   2055
   End
   Begin VB.Label Label2 
      Caption         =   "Valor da chave a ser modificada"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   3615
   End
   Begin VB.Label Label1 
      Caption         =   "Nome da chave a ser modificada:"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3015
   End
End
Attribute VB_Name = "FR_FISCAL_regSintegra_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me

End Sub

Private Sub Command2_Click()

Dim nome_chave, valor_chave As String

nome_chave = Space(20)
valor_chave = Space(100)

nome_chave = CStr(txt_nome.Text)
valor_chave = CStr(txt_valor.Text)

iRetorno = regSintegra_ECF_Daruma(nome_chave, valor_chave)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub
