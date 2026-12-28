VERSION 5.00
Begin VB.Form FR_MenuMODEM_Principal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DarumaFramework -  Modem"
   ClientHeight    =   5040
   ClientLeft      =   2625
   ClientTop       =   3315
   ClientWidth     =   12045
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   12045
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   7680
      TabIndex        =   7
      Top             =   2760
      Width           =   855
   End
   Begin VB.TextBox TB_NovasMensagens 
      Height          =   285
      Left            =   8640
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   2835
      Width           =   2175
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   10920
      TabIndex        =   4
      Top             =   2760
      Width           =   1095
   End
   Begin VB.PictureBox Pic_Painel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      DrawStyle       =   5  'Transparent
      ForeColor       =   &H80000008&
      Height          =   1575
      Left            =   -240
      ScaleHeight     =   1545
      ScaleWidth      =   12225
      TabIndex        =   0
      Top             =   3480
      Width           =   12255
      Begin VB.Image I_DDC_Dual 
         Height          =   1200
         Left            =   9000
         Picture         =   "FR_MODEM.frx":0000
         Top             =   120
         Width           =   2790
      End
      Begin VB.Label LB_ModemTelecom 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MODEM - Daruma TeleCom"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   360
         TabIndex        =   2
         Top             =   360
         Width           =   4335
      End
      Begin VB.Label LB_DLL_Dual 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DLL: DarumaFramework.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   360
         TabIndex        =   1
         Top             =   840
         Width           =   3600
      End
   End
   Begin VB.Label LB_MensagemThread 
      AutoSize        =   -1  'True
      Caption         =   "Thread, verificando se existe novas mensagens no Modem"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   6960
      TabIndex        =   6
      Top             =   3240
      Width           =   5040
   End
   Begin VB.Label LB_Telefone 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Duvidas? Ligue Gratuito! - 0800 770 33 20"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   120
      TabIndex        =   3
      Top             =   3120
      Width           =   5520
   End
   Begin VB.Menu MN_MetodosDarumaFramework 
      Caption         =   "&Métodos para Registro"
      Begin VB.Menu MN_eDefinirProduto_Daruma 
         Caption         =   "Método eDefinirProduto_Daruma"
      End
      Begin VB.Menu MN_regRetornaValorChave_DarumaFramework 
         Caption         =   "Método regRetornaValorChave_DarumaFramework"
      End
      Begin VB.Menu MN_regAlterarValor_Daruma 
         Caption         =   "Método regAlterarValor_Daruma"
      End
      Begin VB.Menu MN_regPorta_MODEM_DarumaFramework 
         Caption         =   "Método regPorta_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_regVelocidade_MODEM_DarumaFramework 
         Caption         =   "Método regVelocidade_MODEM_DarumaFramework"
         Begin VB.Menu MN_regVelocidade_9600 
            Caption         =   "9600"
         End
         Begin VB.Menu MN_regVelocidade_38400 
            Caption         =   "38400"
         End
         Begin VB.Menu MN_regVelocidade_115200 
            Caption         =   "115200"
         End
      End
      Begin VB.Menu MN_regBandejaInicio_MODEM_DarumaFramework 
         Caption         =   "Método regBandejaInicio_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_regTempoAlertar_MODEM_DarumaFramework 
         Caption         =   "Método regTempoAlertar_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_regLerApagar_MODEM_DarumaFramework 
         Caption         =   "Método regLerApagar_MODEM_DarumaFramework"
         Begin VB.Menu MN_regLerApagar_TRUE 
            Caption         =   "TRUE"
         End
         Begin VB.Menu MN_regLerApagar_FALSE 
            Caption         =   "FALSE"
         End
      End
      Begin VB.Menu MN_regThread_MODEM_DarumaFramework 
         Caption         =   "Método regThread_MODEM_DarumaFramework"
         Begin VB.Menu MN_regThread_TRUE 
            Caption         =   "TRUE"
         End
         Begin VB.Menu MN_regThread_FALSE 
            Caption         =   "FALSE"
         End
      End
      Begin VB.Menu MN_regCaptionWinAPP_MODEM_DarumaFramework 
         Caption         =   "Método regCaptionWinAPP_MODEM_DarumaFramework"
      End
   End
   Begin VB.Menu MN_Metodos_Reg 
      Caption         =   "&Métodos de Funções para MODEM"
      Begin VB.Menu MN_eApagarSMS_MODEM_DarumaFramework 
         Caption         =   "Método eApagarSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_eInicializar_MODEM_DarumaFramework 
         Caption         =   "Método eInicializar_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_eTrocarBandeja_MODEM_DarumaFramework 
         Caption         =   "Método eTrocarBandeja_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_eReiniciar_MODEM_DarumaFramework 
         Caption         =   "Método eReiniciar_MODEM_DarumaFramework"
      End
      Begin VB.Menu porta_modem 
         Caption         =   "Método eBuscarPortaVelocidade_Modem_DarumaFramework"
      End
   End
   Begin VB.Menu MN_Metodos_Transmissao_MODEM 
      Caption         =   "&Métodos de &Transmissão para MODEM"
      Begin VB.Menu MN_tEnviarSMS_MODEM_DarumaFramework 
         Caption         =   "Método tEnviarSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu envio_sms_operadora 
         Caption         =   "Método tEnviarSMSOperadora_MODEM_DarumaFramework"
      End
   End
   Begin VB.Menu MN_Metodos_Recepcao_MODEM 
      Caption         =   "&Métodos de &Recepção para MODEM"
      Begin VB.Menu MN_rReceberSMS_MODEM_DarumaFramework 
         Caption         =   "Método rReceberSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rReceberSMSIndice_MODEM_DarumaFramework 
         Caption         =   "Método rReceberSMSIndice_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rListarSMS_MODEM_DarumaFramework 
         Caption         =   "Método rListarSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rListarSMSTelefone_MODEM_DarumaFramework 
         Caption         =   "Método rListarSMSTelefone_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rRetornarEMEI_MODEM_DarumaFramework 
         Caption         =   "Método rRetornarImei_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rRetornarIDSIM_MODEM_DarumaFramework 
         Caption         =   "Método rRetornarIDSIM_MODEM_DarumaFramework"
      End
      Begin VB.Menu rNivelSinalRecebido_MODEM_DarumaFramework 
         Caption         =   "Método rNivelSinalRecebido_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rRetornarOperadora_MODEM_DarumaFramework 
         Caption         =   "Método rRetornarOperadora_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rInfoEstendida_MODEM_DarumaFramework 
         Caption         =   "Método rInfoEstendida_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rTotalSMS_MODEM_DarumaFramework 
         Caption         =   "Método rTotalSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rLerSmsConfirmacao_MODEM_DarumaFramework 
         Caption         =   "Método rLerSmsConfirmacao_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rReceberNotificacao_MODEM_DarumaFramework 
         Caption         =   "Método rReceberNotificacao_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rRetornarNumeroChamada_MODEM_DarumaFramework 
         Caption         =   "Método rRetornarNumeroChamada_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rSmsIndices 
         Caption         =   "Método rSmsIndices_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rReceberTodosSms 
         Caption         =   "Método rReceberTodosSms_MODEM_DarumaFramework"
      End
   End
   Begin VB.Menu MN_ConexaoCSD 
      Caption         =   "Conexão CSD"
      Begin VB.Menu MN_ServicoCSD_DarumaFramework 
         Caption         =   "Serviço CSD - DarumaFramework"
      End
   End
   Begin VB.Menu MN_Metodos_Funcao_MODEM 
      Caption         =   "&Conexão GPRS"
      Begin VB.Menu MN_ConexãoGPRS_DarumaFramework 
         Caption         =   "Conexão GPRS - DarumaFramework"
      End
   End
End
Attribute VB_Name = "FR_MenuMODEM_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()

Unload Me

End Sub


Private Sub BT_Limpar_Click()
TB_NovasMensagens.Text = ""
End Sub

Private Sub envio_sms_operadora_Click()
FR_MODEM_tEnviarSMSOperadora.Show (1)
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

If (KeyCode = VK_F18) Then
TB_NovasMensagens.Text = "Novas Mensagens!!!"
End If

End Sub
Private Sub Form_Load()
Me.KeyPreview = True
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 113 Then
TB_NovasMensagens.Text = "Novas Mensagens!!!"
MsgBox ("Existem novas mensagens, verifique!")
End If
End Sub

Private Sub MN_AlertarSMS_Click()
MN_AlertarSMS.Checked = True
Dim janela As String

janela = "Modem - Daruma Telecom"


If FindWindow(vbNullString, janela) Then
  MsgBox "Existe uma janela aberta com o nome de : " & janela
End If
End Sub

Private Sub MN_ConexãoGPRS_DarumaFramework_Click()
FR_MODEM_ConexaoGPRS.Show (1)
End Sub

Private Sub MN_eApagarSMS_MODEM_DarumaFramework_Click()
FR_MODEM_eApagarSms.Show (1)

End Sub


Private Sub MN_eDefinirProduto_Daruma_Click()

Dim iRetorno As Integer
Dim sProduto As String

sProduto = "MODEM"
  
  iRetorno = eDefinirProduto_Daruma(sProduto)
  
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
  
      Else
      
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
      
End Sub

Private Sub MN_eInicializar_MODEM_DarumaFramework_Click()
Dim iRetorno As Integer

iRetorno = eInicializar_MODEM_DarumaFramework()
If (iRetorno = 1) Then

    MsgBox "Modem Inicializado com sucesso!", vbInformation, "Daruma DLL Framework"

  Else
    
    MsgBox "Erro ao inicializar o Modem.", vbInformation, "Daruma DLL Framework"
      
  End If
End Sub

Private Sub MN_eReiniciar_MODEM_DarumaFramework_Click()
Dim iRetorno As Integer

iRetorno = eReiniciar_MODEM_DarumaFramework()
If (iRetorno = 1) Then
    MsgBox "Operação realizada com sucesso!", vbInformation, "Daruma DLL Framework"
  Else
    MsgBox "Erro ao tentar reiniar!", vbInformation, "Daruma DLL Framework"
  End If
  
End Sub

Private Sub MN_eTrocarBandeja_MODEM_DarumaFramework_Click()
Dim iRetorno As Integer

iRetorno = eTrocarBandeja_MODEM_DarumaFramework()
If (iRetorno = 1) Then
    MsgBox "Bandeja trocada com sucesso!", vbInformation, "Daruma DLL Framework"
  Else
    MsgBox "Erro ao tentar trocar a bandeja!", vbInformation, "Daruma DLL Framework"
      
  End If
End Sub

Private Sub MN_FecharJanela_Click()

Unload Me

End Sub


Private Sub MN_fnApagarSMS_MODEM_DarumaFramework_Click()

FR_MODEM_fnApagar.Show (1)

End Sub

Private Sub MN_regAlterarValor_Daruma_Click()
Dim Str_Valor_Produto_Chave As String
Dim Str_Produto_Chave As String
      
    Str_Produto_Chave = InputBox("Entre com o Path e a chave:", "Daruma Framework", "MODEM\Auditoria")
    Str_Valor_Produto_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "1")
    
      If (Str_Produto_Chave = "") Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regAlterarValor_Daruma(Str_Produto_Chave, Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          MsgBox (Str_Produto_Chave + "=" + Str_Valor_Produto_Chave)
      End If
End Sub

Private Sub MN_regBandejaInicio_MODEM_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  boTexto = InputBox("Digite SIM1 ou SIM2, para definir qual Bandeja o modem deve iniciar", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regBandejaInicio_MODEM_DarumaFramework(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a chave do Registro.", vbInformation, "Daruma DLL Framework"
      End If
      End If
End Sub

Private Sub MN_regCaptionWinAPP_MODEM_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  boTexto = InputBox("Digite o nome da Janela(Caption) que receberá o alerta de SMS UNREAD!", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCaptionWinAPP_MODEM_DarumaFramework(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a chave do Registro.", vbInformation, "Daruma DLL Framework"
      End If
      End If
End Sub

Private Sub MN_regLerApagar_FALSE_Click()

Dim iRetorno As Integer

  MN_regLerApagar_TRUE.Checked = False
  MN_regLerApagar_FALSE.Checked = False
  iRetorno = regLerApagar_MODEM_DarumaFramework("FALSE")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regLerApagar_FALSE.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regLerApagar_TRUE_Click()

Dim iRetorno As Integer

  MN_regLerApagar_TRUE.Checked = False
  MN_regLerApagar_FALSE.Checked = False
  iRetorno = regLerApagar_MODEM_DarumaFramework("TRUE")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regLerApagar_TRUE.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regPorta_MODEM_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer
  
  boTexto = InputBox("Digita a Porta de Comunicação:", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regPorta_MODEM_DarumaFramework(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a Porta de Comunicação, verifique-se a mesma encontra disponivel ou em conflito com outra aplicação.", vbInformation, "Daruma DLL Framework"
      End If
      End If
End Sub

Private Sub MN_regRetornaValorChave_DarumaFramework_Click()

FR_DARUMAFRAMEWORK_regRetornaValorChave_DarumaFramework.Show (1)

End Sub

Private Sub MN_regTempoAlertar_MODEM_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  boTexto = InputBox("Digita o intervalo de tempo para a thread verificar por SMS unread", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regTempoAlertar_MODEM_DarumaFramework(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar o intervalo de tempo de verificação da thread.", vbInformation, "Daruma DLL Framework"
      End If
      End If

End Sub

Private Sub MN_regThread_FALSE_Click()

Dim iRetorno As Integer

  MN_regThread_TRUE.Checked = False
  MN_regThread_FALSE.Checked = False
  iRetorno = regThread_MODEM_DarumaFramework("FALSE")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regThread_FALSE.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regThread_TRUE_Click()

Dim iRetorno As Integer

  MN_regThread_TRUE.Checked = False
  MN_regThread_FALSE.Checked = False
  iRetorno = regThread_MODEM_DarumaFramework("TRUE")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regThread_TRUE.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regVelocidade_115200_Click()

Dim iRetorno As Integer
  MN_regVelocidade_9600.Checked = False
  MN_regVelocidade_38400.Checked = False
  MN_regVelocidade_115200.Checked = False
  iRetorno = regVelocidade_MODEM_DarumaFramework("115200")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regVelocidade_115200.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regVelocidade_38400_Click()

Dim iRetorno As Integer

  MN_regVelocidade_9600.Checked = False
  MN_regVelocidade_38400.Checked = False
  MN_regVelocidade_115200.Checked = False
  iRetorno = regVelocidade_MODEM_DarumaFramework("38400")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regVelocidade_38400.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regVelocidade_9600_Click()

Dim iRetorno As Integer

  MN_regVelocidade_9600.Checked = False
  MN_regVelocidade_38400.Checked = False
  MN_regVelocidade_115200.Checked = False
  iRetorno = regVelocidade_MODEM_DarumaFramework("9600")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regVelocidade_9600.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_rLerSMS_MODEM_DarumaFramework_Click()
FR_MODEM_rLerSMS.Show (1)
End Sub

Private Sub MN_rInfoEstendida_MODEM_DarumaFramework_Click()
Dim sInfoEstendida As String
sInfoEstendida = Space(10)
iRetorno = rInfoEstendida_MODEM_DarumaFramework(sInfoEstendida)
If (iRetorno = 1) Then
MsgBox "Operação Realizada com Sucesso!Índice: " + sInfoEstendida, vbInformation, "Daruma DLL Framework"
Else
MsgBox "Erro ao Retornar Informação.", vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub MN_rLerSmsConfirmacao_MODEM_DarumaFramework_Click()
FR_MODEM_rLerSmsConfirmacao.Show (1)
End Sub

Private Sub MN_rListarSMS_MODEM_DarumaFramework_Click()
FR_MODEM_rListarSMS.Show (1)
End Sub

Private Sub MN_rListarSMSTelefone_MODEM_DarumaFramework_Click()
Dim sTelefone As String

sTelefone = InputBox("Entre com o Telefone:", "Daruma Framework", "012987654321")
If (sTelefone = "") Then
MsgBox "Consulta cancelada", vbInformation, "Daruma DLL Framework"
Else
iRetorno = rListarSMSTelefone_MODEM_DarumaFramework(sTelefone)
    If (iRetorno = 1) Then
    MsgBox "Sms listados com sucesso!", vbInformation, "Daruma DLL Framework"
    Else
    MsgBox "Erro ao listar SMS!" + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
    End If
End If
End Sub

Private Sub MN_rReceberNotificacao_MODEM_DarumaFramework_Click()
FR_MODEM_rReceberNotificacao.Show (1)
End Sub

Private Sub MN_rReceberSMS_MODEM_DarumaFramework_Click()
FR_MODEM_rReceberSMS.Show (1)
End Sub

Private Sub MN_rReceberSMSIndice_MODEM_DarumaFramework_Click()
FR_MODEM_rReceberSmsIndice_MODEM.Show (1)
End Sub

Private Sub MN_rReceberTodosSms_Click()
FR_MODEM_rReceberTodosSms.Show (1)
'FR_MODEM_tEnviarSMSOperadora.Show (1)
End Sub

Private Sub MN_rRetornarEMEI_MODEM_DarumaFramework_Click()
FR_MODEM_rRetornarImei.Show (1)
End Sub

Private Sub MN_rRetornarIDSIM_MODEM_DarumaFramework_Click()
Dim sIDSIM As String
sIDSIM = Space(50)
iRetorno = rRetornarIDSIM_MODEM_DarumaFramework(sIDSIM)
If (iRetorno = 1) Then
MsgBox "Operação Realizada com Sucesso! IDSIM: " + sIDSIM, vbInformation, "Daruma DLL Framework"
Else
Select Case (iRetorno)
      Case "-8":     MsgBox "[-8] - Modem retornou resposta incompleta", vbInformation, "Daruma DLL Framework"
      Case "-3":     MsgBox "[-3] - Modem retornou caractere(s) inválido(s)", vbInformation, "Daruma DLL Framework"
      Case "-2":     MsgBox "[-2] - Modem retornou erro", vbInformation, "Daruma DLL Framework"
      Case "-1":     MsgBox "[-1] - Erro de comunicação serial", vbInformation, "Daruma DLL Framework"
      Case "0":      MsgBox "[0] - Não tem mensagem para ser lida", vbInformation, "Daruma DLL Framework"
    End Select
End If
End Sub

Private Sub MN_rRetornarNumeroChamada_MODEM_DarumaFramework_Click()
Dim sNumero As String
sNumero = Space(14)
iRetorno = rRetornarNumeroChamada_MODEM_DarumaFramework(sNumero)
If (iRetorno = 1) Then
MsgBox "Operação Realizada com Sucesso!Numero: " + sNumero, vbInformation, "Daruma DLL Framework"
Else
    Select Case (iRetorno)
      Case "-8":     MsgBox "[-8] - Modem retornou resposta incompleta", vbInformation, "Daruma DLL Framework"
      Case "-3":     MsgBox "[-3] - Modem retornou caractere(s) inválido(s)", vbInformation, "Daruma DLL Framework"
      Case "-2":     MsgBox "[-2] - Modem retornou erro", vbInformation, "Daruma DLL Framework"
      Case "-1":     MsgBox "[-1] - Erro de comunicação serial", vbInformation, "Daruma DLL Framework"
      Case "0":      MsgBox "[0] - Não tem mensagem para ser lida", vbInformation, "Daruma DLL Framework"
    End Select
End If
End Sub

Private Sub MN_rRetornarOperadora_MODEM_DarumaFramework_Click()
FR_MODEM_rRetornarOperadora.Show (1)
End Sub

Private Sub MN_rSmsIndices_Click()
FR_MODEM_rSmsIndices_MODEM_DarumaFramework.Show (1)
End Sub

Private Sub MN_rTotalSMS_MODEM_DarumaFramework_Click()
FR_MODEM_rTotalSms.Show (1)
End Sub

Private Sub MN_ServicoCSD_DarumaFramework_Click()
FR_MODEM_ServicoCSD_DarumaFramework.Show (1)
End Sub

Private Sub MN_tEnviarSMS_MODEM_DarumaFramework_Click()
FR_MODEM_tEnviarSMS.Show (1)
End Sub


Private Sub porta_modem_Click()

iRetorno = eBuscarPortaVelocidade_MODEM_DarumaFramework()
If (iRetorno = 1) Then
MsgBox "Operação realizada com sucesso!", vbInformation, "Daruma DLL Framework"
Else
MsgBox ("Erro ao encontrar modem, Número do Erro = ( " + CStr(iRetorno) + ")"), vbInformation, "Daruma DLL Framework"
End If

End Sub

Private Sub reiniciar_modem_Click()
iRetorno = eReiniciar_MODEM_DarumaFramework
If (iRetorno = 1) Then
MsgBox ("Operação Realizada com Sucesso!")
Else
MsgBox ("Erro ao reiniciar modem, Número do Erro = (" + CStr(iRetorno) + ")")
End If

End Sub

Private Sub rNivelSinalRecebido_MODEM_DarumaFramework_Click()
FR_MODEM_rNivelSinalRecebido.Show (1)
End Sub
