VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_eTEF_EsperarArquivo_ECF_Daruma 
   Caption         =   "Método eTEF_EsperarArquivo_ECF_Daruma"
   ClientHeight    =   3375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5370
   LinkTopic       =   "FR_FISCAL_eTEF_EsperarArquivo_ECF_Daruma"
   ScaleHeight     =   3375
   ScaleWidth      =   5370
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3720
      TabIndex        =   10
      Top             =   2880
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2160
      TabIndex        =   9
      Top             =   2880
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   255
      Left            =   4800
      TabIndex        =   8
      Top             =   480
      Width           =   375
   End
   Begin VB.TextBox TB_Tempo 
      Height          =   285
      Left            =   240
      TabIndex        =   7
      Text            =   "10"
      Top             =   2160
      Width           =   1935
   End
   Begin VB.OptionButton RB_Nao 
      Caption         =   "NÃO"
      Height          =   255
      Left            =   1320
      TabIndex        =   6
      Top             =   1440
      Width           =   975
   End
   Begin VB.OptionButton RB_Sim 
      Caption         =   "SIM"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   1440
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   240
      TabIndex        =   4
      Top             =   1200
      Width           =   2295
   End
   Begin VB.TextBox TB_Caminho 
      Height          =   285
      Left            =   240
      TabIndex        =   3
      Text            =   "C:\Tef_Dial\Resp\Intpos.001"
      Top             =   480
      Width           =   4335
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   2520
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label3 
      Caption         =   "3) Tempo em espera pelo arquivo de resposta em segundos:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1920
      Width           =   4575
   End
   Begin VB.Label Label2 
      Caption         =   "2) Deseja Travar Teclado?"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "1) Escolha o Diretorio e o Nome do Arquivo de Resposta:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4095
   End
End
Attribute VB_Name = "FR_FISCAL_eTEF_EsperarArquivo_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Path_Arquivo_Resp_TEF As String
Dim Str_TempoEspera As String

        Str_Path_Arquivo_Resp_TEF = TB_Caminho.Text
        Str_TempoEspera = TB_Tempo.Text

        If (RB_Sim.Value = True) Then

            iRetorno = eTEF_EsperarArquivo_ECF_Daruma(Str_Path_Arquivo_Resp_TEF, CInt(Str_TempoEspera), True)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
            iRetorno = eTEF_EsperarArquivo_ECF_Daruma(Str_Path_Arquivo_Resp_TEF, CInt(Str_TempoEspera), False)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        End If
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Command2_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = Mid(CommonDialog1.FileName, 1, Len(CommonDialog1.FileName) - Len(CommonDialog1.FileTitle))
  TB_CaminhoRelatorio.Text = StrTeste
End Sub

