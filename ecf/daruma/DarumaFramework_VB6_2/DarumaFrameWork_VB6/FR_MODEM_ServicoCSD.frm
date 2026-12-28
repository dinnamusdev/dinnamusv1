VERSION 5.00
Begin VB.Form FR_MODEM_ServicoCSD_DarumaFramework 
   Caption         =   "Serviço CSD - DarumaFramework"
   ClientHeight    =   7095
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   9225
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   7320
      TabIndex        =   17
      Top             =   6600
      Width           =   1695
   End
   Begin VB.CommandButton BT_LimparRetorno 
      Caption         =   "Limpar Retorno"
      Height          =   375
      Left            =   5520
      TabIndex        =   16
      Top             =   6600
      Width           =   1695
   End
   Begin VB.TextBox edRetornoDeFuncoes 
      Height          =   315
      Left            =   2400
      TabIndex        =   14
      Top             =   6120
      Width           =   6615
   End
   Begin VB.CommandButton BT_LimparDadosRecebidos 
      Caption         =   "limparReceber"
      Height          =   615
      Left            =   7080
      TabIndex        =   13
      Top             =   5040
      Width           =   1935
   End
   Begin VB.CommandButton BT_ReceberDados 
      Caption         =   "rReceberDadosCsd"
      Height          =   615
      Left            =   4800
      TabIndex        =   12
      Top             =   5040
      Width           =   2055
   End
   Begin VB.CommandButton BT_EnviarDados 
      Caption         =   "tEnviarDadosCsd"
      Height          =   615
      Left            =   2400
      TabIndex        =   11
      Top             =   5040
      Width           =   1935
   End
   Begin VB.CommandButton BT_LimparDadosEnviados 
      Caption         =   "limparEnvio"
      Height          =   615
      Left            =   240
      TabIndex        =   10
      Top             =   5040
      Width           =   1815
   End
   Begin VB.TextBox ED_DadosRecebidos 
      Height          =   2295
      Left            =   4800
      TabIndex        =   9
      Top             =   2640
      Width           =   4215
   End
   Begin VB.TextBox ED_dadosEnviados 
      Height          =   2295
      Left            =   240
      TabIndex        =   8
      Top             =   2640
      Width           =   4095
   End
   Begin VB.CommandButton BT_FinalizarChamada 
      Caption         =   "eFinalizarChamadaCsd"
      Height          =   615
      Left            =   6720
      TabIndex        =   5
      Top             =   1440
      Width           =   2295
   End
   Begin VB.CommandButton BT_RealizarChamada 
      Caption         =   "eRealizarChamadaCsd"
      Height          =   615
      Left            =   4440
      TabIndex        =   4
      Top             =   1440
      Width           =   2175
   End
   Begin VB.TextBox ED_NumTelefone 
      Height          =   375
      Left            =   2040
      TabIndex        =   2
      Top             =   1560
      Width           =   2175
   End
   Begin VB.CommandButton BT_AtivarConexao 
      Caption         =   "eAtivarConexaoCsd"
      Height          =   615
      Left            =   2640
      TabIndex        =   1
      Top             =   480
      Width           =   3255
   End
   Begin VB.Label Label5 
      Caption         =   "RETORNO DAS FUNÇÕES"
      Height          =   255
      Left            =   240
      TabIndex        =   15
      Top             =   6120
      Width           =   2175
   End
   Begin VB.Label Label4 
      Caption         =   "DADOS RECEBIDOS"
      Height          =   255
      Left            =   6240
      TabIndex        =   7
      Top             =   2280
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "DADOS ENVIADOS"
      Height          =   255
      Left            =   1320
      TabIndex        =   6
      Top             =   2280
      Width           =   1695
   End
   Begin VB.Label Label2 
      Caption         =   "Número a ser discado:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   1560
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Configuração inicial para o modem que receberá a chamada csd"
      Height          =   255
      Left            =   2040
      TabIndex        =   0
      Top             =   120
      Width           =   4695
   End
End
Attribute VB_Name = "FR_MODEM_ServicoCSD_DarumaFramework"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_AtivarConexao_Click()
Dim iRetorno As Integer

iRetorno = eAtivarConexaoCsd_MODEM_DarumaFramework()
If (iRetorno = 1) Then

    MsgBox "Conexao ativa com sucesso!", vbInformation, "Daruma DLL Framework"

  Else
    
    MsgBox "Erro ao tentar ativar a conexao CSD.", vbInformation, "Daruma DLL Framework"
      
  End If
End Sub

Private Sub BT_EnviarDados_Click()
Dim iRetorno As Integer
Dim sDados As String
   
sDados = ED_dadosEnviados.Text

iRetorno = tEnviarDadosCsd_MODEM_DarumaFramework(sDados)
edRetornoDeFuncoes.Text = iRetorno

End Sub

Private Sub BT_Fechar_Click()

Unload Me

End Sub

Private Sub BT_FinalizarChamada_Click()
Dim iRetorno As Integer

iRetorno = eFinalizarChamadaCsd_MODEM_DarumaFramework()
If (iRetorno = 1) Then
    MsgBox "Conexao Finalizada com sucesso!", vbInformation, "Daruma DLL Framework"
    Else
    MsgBox "Erro ao tentar Finalizar a conexao CSD!", vbInformation, "Daruma DLL Framework"
    edRetornoDeFuncoes.Text = iRetorno
    End If
End Sub

Private Sub BT_LimparDadosEnviados_Click()
   edRetornoDeFuncoes.Text = ""
   ED_dadosEnviados.Text = ""
End Sub

Private Sub BT_LimparDadosRecebidos_Click()
  edRetornoDeFuncoes.Text = ""
  ED_DadosRecebidos.Text = ""
End Sub

Private Sub BT_LimparRetorno_Click()
 edRetornoDeFuncoes.Text = ""
End Sub

Private Sub BT_RealizarChamada_Click()
Dim iRetorno As Integer
Dim sNumTel As String

sNumTel = ED_NumTelefone.Text
iRetorno = eRealizarChamadaCsd_MODEM_DarumaFramework(sNumTel)
If (iRetorno = 1) Then
    MsgBox "Chamada Realizada com sucesso.!", vbInformation, "Daruma DLL Framework"
    Else
    MsgBox "Erro ao tentar Realizar a chamda CSD!", vbInformation, "Daruma DLL Framework"
    edRetornoDeFuncoes.Text = iRetorno
    End If
End Sub

Private Sub BT_ReceberDados_Click()
Dim iRetorno As Integer
Dim sDados As String

sDados = Space(100)
iRetorno = rReceberDadosCsd_MODEM_DarumaFramework(sDados)
   If (iRetorno = 1) Then
    ED_DadosRecebidos.Text = sDados
    edRetornoDeFuncoes.Text = iRetorno
    End If
End Sub
