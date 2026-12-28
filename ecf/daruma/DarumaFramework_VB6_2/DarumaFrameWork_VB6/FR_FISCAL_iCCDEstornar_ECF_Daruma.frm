VERSION 5.00
Begin VB.Form FR_FISCAL_iCCDEstornar_ECF_Daruma 
   Caption         =   "Método iCCDEstornar_ECF_Daruma"
   ClientHeight    =   2610
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5295
   LinkTopic       =   "FR_FISCAL_iCCDEstornar_ECF_Daruma"
   ScaleHeight     =   2610
   ScaleWidth      =   5295
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_COO 
      Height          =   375
      Left            =   1320
      TabIndex        =   8
      Text            =   "999999"
      Top             =   120
      Width           =   3855
   End
   Begin VB.TextBox TB_Nome 
      Height          =   375
      Left            =   1320
      TabIndex        =   4
      Text            =   "Daruma Developer Community"
      Top             =   1080
      Width           =   3855
   End
   Begin VB.TextBox TB_Endereco 
      Height          =   375
      Left            =   1320
      TabIndex        =   3
      Text            =   "Av. Shishima Hifumi, 2911. 4 andar - Sala. 406  - São José dos Campos - São Paulo"
      Top             =   1560
      Width           =   3855
   End
   Begin VB.TextBox TB_CPFCNPJ 
      Height          =   375
      Left            =   1320
      TabIndex        =   2
      Text            =   "123.123.123-99"
      Top             =   600
      Width           =   3855
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2160
      TabIndex        =   1
      Top             =   2160
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3720
      TabIndex        =   0
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "COO:"
      Height          =   255
      Left            =   720
      TabIndex        =   9
      Top             =   240
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   720
      TabIndex        =   7
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "CPF/CNPJ:"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   720
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCCDEstornar_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_COO As String
Dim Str_CPF As String
Dim Str_Nome As String
Dim Str_Endereco As String

        Str_COO = TB_COO.Text
        Str_CPF = TB_CPFCNPJ.Text
        Str_Nome = TB_Nome.Text
        Str_Endereco = TB_Endereco.Text

        iRetorno = iCCDEstornar_ECF_Daruma(Str_COO, Str_CPF, Str_Nome, Str_Endereco)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

