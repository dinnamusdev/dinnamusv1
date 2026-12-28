VERSION 5.00
Begin VB.Form FR_FISCAL_iCCDAbrirEstorno_ECF_Daruma 
   Caption         =   "Método iCCDAbrirEstorno_ECF_Daruma"
   ClientHeight    =   2880
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5310
   LinkTopic       =   "Form1"
   ScaleHeight     =   2880
   ScaleWidth      =   5310
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   5
      Top             =   2280
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2040
      TabIndex        =   4
      Top             =   2280
      Width           =   1455
   End
   Begin VB.TextBox TB_CPFCNPJ 
      Height          =   375
      Left            =   1200
      TabIndex        =   3
      Text            =   "123.123.123-99"
      Top             =   720
      Width           =   3855
   End
   Begin VB.TextBox TB_Endereco 
      Height          =   375
      Left            =   1200
      TabIndex        =   2
      Text            =   "Av. Shishima Hifumi, 2911. 4 andar - Sala. 406  - São José dos Campos - São Paulo"
      Top             =   1680
      Width           =   3855
   End
   Begin VB.TextBox TB_Nome 
      Height          =   375
      Left            =   1200
      TabIndex        =   1
      Text            =   "Daruma Developer Community"
      Top             =   1200
      Width           =   3855
   End
   Begin VB.TextBox TB_COO 
      Height          =   375
      Left            =   1200
      TabIndex        =   0
      Text            =   "999999"
      Top             =   240
      Width           =   3855
   End
   Begin VB.Label Label4 
      Caption         =   "CPF/CNPJ:"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   360
      TabIndex        =   8
      Top             =   1800
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   600
      TabIndex        =   7
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "Doc.Origem:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   360
      Width           =   975
   End
End
Attribute VB_Name = "FR_FISCAL_iCCDAbrirEstorno_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim StrCOO As String
Dim StrCPF As String
Dim StrNome As String
Dim StrEndereco As String

StrCOO = TB_COO.Text
StrCPF = TB_CPFCNPJ.Text
StrNome = TB_Nome.Text
StrEndereco = TB_Endereco.Text

iRetorno = iCCDAbrirEstorno_ECF_Daruma(StrCOO, StrCPF, StrNome, StrEndereco)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub
