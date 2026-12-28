VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFAbrir_ECF_Daruma 
   Caption         =   "Método iCNFAbrir_ECF_Daruma"
   ClientHeight    =   2490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5595
   LinkTopic       =   "FR_FISCAL_iCNFAbrir_ECF_Daruma"
   ScaleHeight     =   2490
   ScaleWidth      =   5595
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Nome 
      Height          =   375
      Left            =   1320
      TabIndex        =   4
      Text            =   "Desenvolvedores Daruma"
      Top             =   960
      Width           =   3855
   End
   Begin VB.TextBox TB_Endereco 
      Height          =   375
      Left            =   1320
      TabIndex        =   3
      Text            =   "Av. Shishima Hifumi , 2911"
      Top             =   1440
      Width           =   3855
   End
   Begin VB.TextBox TB_CPFCNPJ 
      Height          =   375
      Left            =   1320
      TabIndex        =   2
      Text            =   "45.170.289/0001-25"
      Top             =   480
      Width           =   3855
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   1
      Top             =   2040
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4080
      TabIndex        =   0
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Informe os Dados do Cliente:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   6135
   End
   Begin VB.Label Label2 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   720
      TabIndex        =   7
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "CPF/CNPJ:"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFAbrir_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Texto_CPF As String
Dim Str_Texto_Nome As String
Dim Str_Texto_Endereco As String

        Str_Texto_CPF = TB_CPFCNPJ.Text
        Str_Texto_Nome = TB_Nome.Text
        Str_Texto_Endereco = TB_Endereco.Text
        iRetorno = iCNFAbrir_ECF_Daruma(Str_Texto_CPF, Str_Texto_Nome, Str_Texto_Endereco)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

