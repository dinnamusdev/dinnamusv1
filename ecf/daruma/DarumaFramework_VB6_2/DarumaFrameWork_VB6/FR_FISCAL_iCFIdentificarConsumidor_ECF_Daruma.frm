VERSION 5.00
Begin VB.Form FR_FISCAL_iCFIdentificarConsumidor_ECF_Daruma 
   Caption         =   "Método iCFIdentificarConsumidor_ECF_Daruma"
   ClientHeight    =   2610
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5730
   LinkTopic       =   "FR_FISCAL_iCFIdentificarConsumidor_ECF_Daruma"
   ScaleHeight     =   2610
   ScaleWidth      =   5730
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Nome 
      Height          =   375
      Left            =   1440
      TabIndex        =   4
      Text            =   "Desenvolvedores Daruma"
      Top             =   1080
      Width           =   3855
   End
   Begin VB.TextBox TB_Endereco 
      Height          =   375
      Left            =   1440
      TabIndex        =   3
      Text            =   "Av. Shishima Hifumi , 2911"
      Top             =   1560
      Width           =   3855
   End
   Begin VB.TextBox TB_CPFCNPJ 
      Height          =   375
      Left            =   1440
      TabIndex        =   2
      Text            =   "45.170.289/0001-25"
      Top             =   600
      Width           =   3855
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2520
      TabIndex        =   1
      Top             =   2160
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4200
      TabIndex        =   0
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Informe os Dados do Cliente:"
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   240
      Width           =   2175
   End
   Begin VB.Label Label2 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   840
      TabIndex        =   7
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   600
      TabIndex        =   6
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "CPF/CNPJ:"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   720
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCFIdentificarConsumidor_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_CNPJ, Str_Nome, Str_Endereco As String

Str_CNPJ = TB_CPFCNPJ.Text
Str_Nome = TB_Nome.Text
Str_Endereco = TB_Endereco.Text

iRetorno = iCFIdentificarConsumidor_ECF_Daruma(Str_Nome, Str_Endereco, Str_CNPJ)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

