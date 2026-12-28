VERSION 5.00
Begin VB.Form FR_MenuMODEM_Principal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Modem - Daruma Telecom"
   ClientHeight    =   5040
   ClientLeft      =   3465
   ClientTop       =   3330
   ClientWidth     =   12045
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   12045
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
         Picture         =   "FR_MODEM_MIN200.frx":0000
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
         Top             =   1080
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
      Caption         =   "&Métodos para DarumaFramework"
      Begin VB.Menu MN_eDefinirProduto_Daruma 
         Caption         =   "Método eDefinirProduto_Daruma"
      End
      Begin VB.Menu MN_regRetornaValorChave_DarumaFramework 
         Caption         =   "Método regRetornaValorChave_DarumaFramework"
      End
   End
   Begin VB.Menu MN_Metodos_Reg 
      Caption         =   "Métodos para &Registro(Registry)"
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
      Begin VB.Menu MN_regPorta_MODEM_DarumaFramework 
         Caption         =   "Método regPorta_MODEM_DarumaFramework"
         Shortcut        =   ^P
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
      Begin VB.Menu MN_regCaptionWinAPP_MODEM_DarumaFramework 
         Caption         =   "Método regCaptionWinAPP_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_regBandejaInicio_MODEM_DarumaFramework 
         Caption         =   "Método regBandejaInicio_MODEM_DarumaFramework"
      End
   End
   Begin VB.Menu MN_Metodos_Funcao_MODEM 
      Caption         =   "Métodos de &Funções para MODEM"
      Begin VB.Menu MN_eApagarSMS_MODEM_DarumaFramework 
         Caption         =   "Método eApagarSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_eInicializar_MODEM_DarumaFramework 
         Caption         =   "Método eInicializar_MODEM_DarumaFramework"
      End
      Begin VB.Menu rNivelSinalRecebido_MODEM_DarumaFramework 
         Caption         =   "Método rNivelSinalRecebido_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_eTrocarBandeja_MODEM_DarumaFramework 
         Caption         =   "Método eTrocarBandeja_MODEM_DarumaFramework"
      End
   End
   Begin VB.Menu MN_Metodos_Transmissao_MODEM 
      Caption         =   "Métodos de &Transmissão para MODEM"
      Begin VB.Menu MN_tEnviarSMS_MODEM_DarumaFramework 
         Caption         =   "Método tEnviarSMS_MODEM_DarumaFramework"
         Shortcut        =   ^E
      End
   End
   Begin VB.Menu MN_Metodos_Recepcao_MODEM 
      Caption         =   "Métodos de &Recepção para MODEM"
      Begin VB.Menu MN_rReceberSMS_MODEM_DarumaFramework 
         Caption         =   "Método rReceberSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_AlertarSMS 
         Caption         =   "Alertar SMS"
      End
      Begin VB.Menu MN_rListarSMS_MODEM_DarumaFramework 
         Caption         =   "Método rListarSMS_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rRetornarEMEI_MODEM_DarumaFramework 
         Caption         =   "Método rRetornarEMEI_MODEM_DarumaFramework"
      End
      Begin VB.Menu MN_rRetornarOperadora_MODEM_DarumaFramework 
         Caption         =   "Método rRetornarOperadora_MODEM_DarumaFramework"
      End
   End
   Begin VB.Menu MN_FecharJanela 
      Caption         =   "&Fechar Janela"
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

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

If (KeyCode = VK_F18) Then
TB_NovasMensagens.Text = "Novas Mensagens!!!"
End If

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

Private Sub MN_FecharJanela_Click()

Unload Me

End Sub


Private Sub MN_fnApagarSMS_MODEM_DarumaFramework_Click()

FR_MODEM_fnApagar.Show (1)

End Sub

Private Sub MN_fnFinalizar_MODEM_DarumaFramework_Click()

Dim iRetorno As Integer

iRetorno = fnFinalizar_MODEM_DarumaFramework()
If (iRetorno = 1) Then

    MsgBox "Modem Finalizado com sucesso!", vbInformation, "Daruma DLL Framework"

  Else
    
    MsgBox "Erro ao Finalizar o Modem.", vbInformation, "Daruma DLL Framework"
      
  End If

End Sub

Private Sub MN_fnGravarChave_MODEM_DarumaFramework_Click()

FR_MODEM_fnGravarChave.Show (1)

End Sub

Private Sub MN_fnInicializar_MODEM_DarumaFramework_Click()


Dim iRetorno As Integer

iRetorno = fnInicializar_MODEM_DarumaFramework()
If (iRetorno = 1) Then

    MsgBox "Modem Inicializado com sucesso!", vbInformation, "Daruma DLL Framework"

  Else
    
    MsgBox "Erro ao Inicializar o Modem.", vbInformation, "Daruma DLL Framework"
      
  End If


End Sub

Private Sub MN_fnReseta_MODEM_DarumaFramework_Click()

Dim iRetorno As Integer

iRetorno = fnReseta_MODEM_DarumaFramework()
If (iRetorno = 1) Then

    MsgBox "Modem Resetado com sucesso!", vbInformation, "Daruma DLL Framework"

  Else
    
    MsgBox "Erro ao Resetar o Modem.", vbInformation, "Daruma DLL Framework"
      
  End If

End Sub

Private Sub MN_regApagar_FALSE_Click()

Dim iRetorno As Integer

  MN_regApagar_TRUE.Checked = False
  MN_regApagar_FALSE.Checked = False
  iRetorno = regApagar_MODEM_DarumaFramework("FALSE")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regApagar_FALSE.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regApagar_TRUE_Click()

Dim iRetorno As Integer

  MN_regApagar_TRUE.Checked = False
  MN_regApagar_FALSE.Checked = False
  iRetorno = regApagar_MODEM_DarumaFramework("TRUE")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regApagar_TRUE.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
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

Private Sub MN_rLerUltimoSMS_MODEM_DarumaFramework_Click()

FR_MODEM_rLerUltimoSMS.Show (1)

End Sub

Private Sub MN_tEnviarComando_MODEM_DarumaFramework_Click()

FR_MODEM_tEnviarComando.Show (1)

End Sub

Private Sub MN_tEnviarSMS_MODEM_DarumaFramework_Click()

FR_MODEM_tEnviarSMS.Show (1)

End Sub
