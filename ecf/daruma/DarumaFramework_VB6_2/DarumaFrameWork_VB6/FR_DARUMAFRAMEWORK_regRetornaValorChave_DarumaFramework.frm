VERSION 5.00
Begin VB.Form FR_DARUMAFRAMEWORK_regRetornaValorChave_DarumaFramework 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método regRetornaValorChave_DarumaFramework"
   ClientHeight    =   2130
   ClientLeft      =   7485
   ClientTop       =   2535
   ClientWidth     =   7875
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2130
   ScaleWidth      =   7875
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3240
      TabIndex        =   13
      Top             =   1560
      Width           =   1095
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1920
      TabIndex        =   12
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Frame FRA_NomeProduto 
      Caption         =   "Nome dos Produtos:"
      Height          =   2055
      Left            =   4560
      TabIndex        =   6
      Top             =   0
      Width           =   3255
      Begin VB.Label LB_ECF 
         AutoSize        =   -1  'True
         Caption         =   "ECF - Impressoras Fiscais"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1440
         Width           =   1800
      End
      Begin VB.Label LB_Modem 
         AutoSize        =   -1  'True
         Caption         =   "MODEM - Modems MIN100/200"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   1080
         Width           =   2310
      End
      Begin VB.Label LB_DUAL 
         AutoSize        =   -1  'True
         Caption         =   "DUAL - Mini-Impressoras"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   720
         Width           =   1740
      End
      Begin VB.Label Label1 
         Height          =   135
         Left            =   360
         TabIndex        =   8
         Top             =   840
         Width           =   2415
      End
      Begin VB.Label LB_TA2000 
         AutoSize        =   -1  'True
         Caption         =   "TA2000 - MiniTerminais TA2000"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   360
         Width           =   2280
      End
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   120
      TabIndex        =   5
      Top             =   1560
      Width           =   1455
   End
   Begin VB.TextBox TB_Chave 
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   3375
   End
   Begin VB.TextBox TB_Produto 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   3375
   End
   Begin VB.Label LB_Valor 
      AutoSize        =   -1  'True
      Caption         =   "Valor resgatado:"
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   1320
      Width           =   1155
   End
   Begin VB.Label LB_Chave 
      AutoSize        =   -1  'True
      Caption         =   "Informe a chave no qual gostaria de verificar o conteudo:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   4050
   End
   Begin VB.Label LB_Produto 
      AutoSize        =   -1  'True
      Caption         =   "Informe abaixo qual produto ira trabalhar:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2880
   End
End
Attribute VB_Name = "FR_DARUMAFRAMEWORK_regRetornaValorChave_DarumaFramework"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

  Dim str_produto As String
  Dim Str_Chave As String
  Dim Str_Valor As String
 

  str_produto = TB_Produto.Text
  Str_Chave = TB_Chave.Text

  Str_Valor = Space(100)
  iRetorno = regRetornaValorChave_DarumaFramework(str_produto, Str_Chave, Str_Valor)
  
  If (iRetorno = 1) Then
    MsgBox "Solicitacao concluida com sucesso, segue o conteudo da Chave.", vbInformation, "Daruma DLL Framework"
    TB_Valor.Text = Str_Valor
  Else
    MsgBox "Erro ao solicitar as informacoes da Chave, verificar.", vbInformation, "Daruma DLL Framework"
   
  End If
     
End Sub

Private Sub BT_Fechar_Click()

Unload Me

End Sub

