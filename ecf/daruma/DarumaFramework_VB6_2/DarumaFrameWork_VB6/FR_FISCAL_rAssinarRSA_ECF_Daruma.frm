VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rAssinarRSA_ECF_Daruma 
   Caption         =   "Método rAssinarRSA_ECF_Daruma"
   ClientHeight    =   4110
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7005
   LinkTopic       =   "FR_FISCAL_rAssinarRSA_ECF_Daruma"
   ScaleHeight     =   4110
   ScaleWidth      =   7005
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_GerarEspelho 
      Caption         =   "Gerar"
      Height          =   375
      Left            =   3600
      TabIndex        =   9
      Top             =   3600
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5280
      TabIndex        =   8
      Top             =   3600
      Width           =   1455
   End
   Begin VB.TextBox TB_Assinatura 
      Height          =   1725
      Left            =   120
      TabIndex        =   6
      Top             =   1680
      Width           =   6735
   End
   Begin VB.TextBox TB_CaminhoChavePrivada 
      Height          =   285
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   6015
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   255
      Left            =   6360
      TabIndex        =   3
      Top             =   960
      Width           =   375
   End
   Begin VB.TextBox TB_CaminhoArquivo 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   6015
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   255
      Left            =   6360
      TabIndex        =   0
      Top             =   360
      Width           =   375
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   720
      Top             =   3600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label2 
      Caption         =   "Assinatura Gerada:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1440
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Caminho da chave privada gerada pelo puttyGen:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   3855
   End
   Begin VB.Label Label4 
      Caption         =   "Caminho do arquivo a ser assinado:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   3375
   End
End
Attribute VB_Name = "FR_FISCAL_rAssinarRSA_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_GerarEspelho_Click()
Dim Str_CaminhoArquivo As String
Dim Str_CaminhoChavePrivada As String
Dim Str_Assinatura As String

        Str_Assinatura = Space(300)
        Str_CaminhoArquivo = TB_CaminhoArquivo.Text
        Str_CaminhoChavePrivada = TB_CaminhoChavePrivada.Text

        iRetorno = rAssinarRSA_ECF_Daruma(Str_CaminhoArquivo, Str_CaminhoChavePrivada, Str_Assinatura)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Assinatura.Text = Str_Assinatura
End Sub

Private Sub Command1_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_CaminhoArquivo.Text = StrTeste
End Sub

Private Sub Command2_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_CaminhoChavePrivada.Text = StrTeste
End Sub

