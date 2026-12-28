VERSION 5.00
Begin VB.Form FR_MenuImpressoraDual_Principal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   $"FR_MenuImpressoraDual_Principal.frx":0000
   ClientHeight    =   5160
   ClientLeft      =   5070
   ClientTop       =   3930
   ClientWidth     =   12810
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   12810
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   10920
      TabIndex        =   4
      Top             =   2880
      Width           =   1335
   End
   Begin VB.PictureBox Pic_Painel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      DrawStyle       =   5  'Transparent
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   0
      ScaleHeight     =   1665
      ScaleWidth      =   12825
      TabIndex        =   0
      Top             =   3480
      Width           =   12855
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
         Left            =   240
         TabIndex        =   2
         Top             =   1080
         Width           =   3600
      End
      Begin VB.Label LB_INFiscal 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Impressoras Não-Fiscal"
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
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   3780
      End
      Begin VB.Image I_DDC_Dual 
         Height          =   1200
         Left            =   9720
         Picture         =   "FR_MenuImpressoraDual_Principal.frx":009C
         Top             =   360
         Width           =   2790
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Duvidas? Ligue Gratuito! - 0800 770 33 20"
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
      Left            =   240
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
   Begin VB.Menu MN_MRegistro 
      Caption         =   "Métodos para &Registro(Registry)"
      Begin VB.Menu MN_regAguardarProcesso_DUAL_DarumaFramework 
         Caption         =   "Método regAguardarProcesso_DUAL_DarumaFramework"
         Begin VB.Menu MN_regAguardar_Habilitar 
            Caption         =   "1 - Habilitar"
         End
         Begin VB.Menu MN_regAguardar_Desabilitar 
            Caption         =   "0 - Desabilitar"
         End
      End
      Begin VB.Menu MN_regEnterFinal_DUAL_DarumaFramework 
         Caption         =   "Método regEnterFinal_DUAL_DarumaFramework"
         Begin VB.Menu MN_regEnterFinal_Habilitar 
            Caption         =   "1 - Habilitar"
         End
         Begin VB.Menu MN_regEnterFinal_Desabilitar 
            Caption         =   "0 - Desabilitar"
         End
      End
      Begin VB.Menu MN_regLinhasGuilhotina_DUAL_DarumaFramework 
         Caption         =   "Método regLinhasGuilhotina_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_regModoGaveta_DUAL_DarumaFramework 
         Caption         =   "Método regModoGaveta_DUAL_DarumaFramework"
         Begin VB.Menu MN_regGaveta_Padrao 
            Caption         =   "0 - Padrão"
         End
         Begin VB.Menu MN_regGaveta_AlteraPadrao 
            Caption         =   "1 - Altera Padrão"
         End
      End
      Begin VB.Menu MN_regPortaComunicacao_DUAL_DarumaFramework 
         Caption         =   "Método regPortaComunicacao_DUAL_DarumaFramework"
         Shortcut        =   ^P
      End
      Begin VB.Menu MN_regTabulacao_DUAL_DarumaFramework 
         Caption         =   "Método regTabulacao_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_regTermica_DUAL_DarumaFramework 
         Caption         =   "Método regTermica_DUAL_DarumaFramework"
         Begin VB.Menu MN_regTermica_Habilitar 
            Caption         =   "1 - Habilitar"
         End
         Begin VB.Menu MN_regTermica_Desabilitar 
            Caption         =   "0 - Desabilitar"
         End
      End
      Begin VB.Menu MN_regVelocidade_DUAL_DarumaFramework 
         Caption         =   "Método regVelocidade_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_regCodePageAutomatico_DUAL_DarumaFramework 
         Caption         =   "Método regCodePageAutomatico_DUAL_DarumaFramework"
         Begin VB.Menu MN_regCodePageAutomatico_DUAL_DarumaFramework_Habilitar 
            Caption         =   "1 - Habilitar"
         End
         Begin VB.Menu MN_regCodePageAutomatico_DUAL_DarumaFramework_Desabilitar 
            Caption         =   "0 - Desabilitar"
         End
      End
      Begin VB.Menu MN_regZeroCortado_DUAL_DarumaFramework 
         Caption         =   "Método regZeroCortado_DUAL_DarumaFramework"
         Begin VB.Menu MN_regZeroCortado_DUAL_DarumaFramework_Habilitar 
            Caption         =   "1 - Habilitar"
         End
         Begin VB.Menu MN_regZeroCortado_DUAL_DarumaFramework_Desabilitar 
            Caption         =   "0 - Desabilitar"
         End
      End
   End
   Begin VB.Menu MN_Status 
      Caption         =   "Métodos para &Status e Testes"
      Begin VB.Menu MN_rStatusImpressora_DUAL_DarumaFramework 
         Caption         =   "Método rStatusImpressora_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_rStatusGaveta_DUAL_DarumaFramework 
         Caption         =   "Método rStatusGaveta_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_rStatusDocumento_DUAL_DarumaFramework 
         Caption         =   "Método rStatusDocumento_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_Testes 
         Caption         =   "Menu para Testes"
         Begin VB.Menu MN_Testes_LoopingStatus 
            Caption         =   "Teste para Looping de verificação de Status"
         End
         Begin VB.Menu MN_Testes_LoopingDoc 
            Caption         =   "Teste para Looping de verificação de Status de Documento"
         End
      End
   End
   Begin VB.Menu MN_AutenticaImpressao 
      Caption         =   "Métodos para &Autenticação e Impressão"
      Begin VB.Menu MN_iImprimirTexto_DUAL_DarumaFramework 
         Caption         =   "Método iImprimirTexto_DUAL_DarumaFramework"
         Shortcut        =   ^I
      End
      Begin VB.Menu MN_iImprimirArquivo_DUAL_DarumaFramework 
         Caption         =   "Método iImprimirArquivo_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_iAutenticarDocumento_DUAL_DarumaFramework 
         Caption         =   "Método iAutenticarDocumento_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_iAcionarGaveta_DUAL_DarumaFramework 
         Caption         =   "Método iAcionarGaveta_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_iEnviarBMP_DUAL_DarumaFramework 
         Caption         =   "Método iEnviarBMP_DUAL_DarumaFramework"
      End
   End
   Begin VB.Menu MN_Exemplos 
      Caption         =   "E&xemplos"
      Begin VB.Menu MN_Exemplo1 
         Caption         =   "Exemplo 1 (Buffer)"
      End
      Begin VB.Menu MN_Exemplo2 
         Caption         =   "Exemplo 2 (Tabulação)"
      End
      Begin VB.Menu MN_Exemplo3 
         Caption         =   "Exemplo 3 (Linha-a-Linha)"
      End
      Begin VB.Menu MN_Exemplo4 
         Caption         =   "Exemplo 4 (Formulario)"
      End
   End
   Begin VB.Menu MN_FecharDual 
      Caption         =   "&Fechar Janela"
   End
End
Attribute VB_Name = "FR_MenuImpressoraDual_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()

Unload Me

End Sub

Private Sub MN_eDefinirProduto_Daruma_Click()

Dim iRetorno As Integer
Dim sProduto As String

sProduto = "DUAL"
  
  iRetorno = regCodePageAutomatico_DUAL_DarumaFramework("sProduto")
  
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
  
      Else
      
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
      
End Sub

Private Sub MN_Exemplo1_Click()

Dim iRetorno As Integer

iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>~</tc><l></l>" + _
"<ce><e><b>CENTRO DE DANÇA FLASH</b></e></ce>" + _
"<l></l><tc>~</tc>" + _
"<tb>Rua: <c>XV de Novembro N 785 Centro - SP  BR</c>" + _
"<tb><i>Fone: 6234-5678 <tb>Fax:6324-5678</i>" + _
"<tb>Data: <dt></dt><tb><tb>Hora: <hr></hr>" + _
"<tb>Pedido:00069<tb><tb>Cliente:00013" + _
"<ce><b>Atividades Escolhidas:</b></ce>" + _
"<tb>SAMBA<tb>+<tb>BOLERO<tb>+<tb>FORRÓ" + _
"<l></l><tb><i><e><b>Valor: 55,00</b></e></i><l></l>" + _
"<tb><c>Vencimento: 10-03-05</c>" + _
"<tb><c>o não pagamento implica no cancelamento da vaga </c>" + _
"<tb>Início dia 01 de Fevereiro as 17:30hr" + _
"<l></l><tb>Venha Dançar!!!<l></l>" + _
"<ce><s><c>Samba,Bolero,Soltinho,Forró,Zouk</c></s></ce>" + _
"<ad>Obrigado.</ad>", 0)
'IMPRIMINDO A DECIMA SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sl>7</sl><sn></sn>", 0)

        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro, na impressão do Exemplo 1!", vbInformation, "Daruma DLL Framework"
            End If

End Sub

Private Sub MN_Exemplo2_Click()

Dim iRetorno As Integer

iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb><b>FRAB<tb>Ano<tb>Modelo<tb>Valor<tb>Cor</b>", 0)
'IMPRIMINDO A PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>GM<tb>2000<tb>Corsa<tb>12.000<tb>Azul", 0)
'IMPRIMINDO A SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Ford<tb>2005<tb>Fiesta<tb>14.000<tb>Verde", 0)
'IMPRIMINDO A TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Fiat<tb>1998<tb>Uno Mille<tb>9.000<tb>Branco", 0)
'IMPRIMINDO A QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>GM<tb>1997<tb>Vectra<tb>18.000<tb>Prata", 0)
'IMPRIMINDO A QUINTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>GM<tb>1999<tb>Tigra<tb>17.000<tb>Verde", 0)
'IMPRIMINDO A SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Ford<tb>2001<tb>Versalhes<tb>5.000<tb>Vinho", 0)
'IMPRIMINDO A SÉTIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>GM<tb>1998<tb>Corsa<tb>10.000<tb>Preto", 0)
'IMPRIMINDO A OITAVA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Fiat<tb>1996<tb>Fiurino<tb>6.000<tb>Branca", 0)
'IMPRIMINDO A NONA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>WV<tb>1979<tb>Fusca<tb>3.000<tb>Bordo", 0)
'IMPRIMINDO A DECIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>GM<tb>1996<tb>Vectra<tb>16.000<tb>Grafite", 0)
'IMPRIMINDO A DECIMA PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Fiat<tb>1985<tb>Fiat147<tb>3.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Hond<tb>2003<tb>Civic<tb>28.000<tb>Preto", 0)
'IPRIMINDO A DECIMA TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Fiat<tb>1999<tb>Palio<tb>12.000<tb>Cinza", 0)
'IMPRIMINDO A DECIMA QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>GM<tb>2003<tb>Celta<tb>17.000<tb>Branco<sl>7</sl>", 0)


        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro, na impressão do Exemplo 2!", vbInformation, "Daruma DLL Framework"
            End If

End Sub

Private Sub MN_Exemplo3_Click()

Dim iRetorno As Integer

iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>#</tc>", 0)
'IMPRIMINDO A PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e><ce>ACADEMIA NEW SPORTS</ce></e>", 0)
'IMPRIMINDO A SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb><i>Rua Nossa Senhora da Luz</i>, 350", 0)
'IMPRIMINDO A TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb><i>Jardim Social   -   Curitiba   -  PR</i>", 0)
'IMPRIMINDO A QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>CNPJ 04.888.968/0001-79<tb><e>234-5678<l></l></e>", 0)
'IMPRIMINDO A QUINTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>#</tc><l></l>", 0)
'IMPRIMINDO A SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<i><dt></dt><i>", 0)
'IMPRIMINDO A SÉTIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ad>Recibo nr.258963</ad><l></l>", 0)
'IMPRIMINDO A OITAVA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Nome : </c><b>ELAINE MARIA</b><sp>5</sp>(545)<l></l>", 0)
'IMPRIMINDO A NONA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Plano : </c><b>MUSCULAÇÃO NOTURNO</b><sp>5</sp>(5)<l></l>", 0)
'IMPRIMINDO A DECIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><e>VALOR PAGO : 45,00</e></ce>", 0)
'IMPRIMINDO A DECIMA PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Ref. ao período de 03/04/2005 até 03/05/2005</c><l></l>", 0)
'IMPRIMINDO A DECIMA SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Obs: MENSALIDADE</c><l></l>", 0)
'IMPRIMINDO A DECIMA TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>_</tc><l></l>", 0)
'IMPRIMINDO A DECIMA QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><e>WWW.ACADEMIANEW.COM.BR</e></ce>", 0)
'IMPRIMINDO A DECIMA QUINTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>_</tc><l></l>", 0)
'IMPRIMINDO A DECIMA SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><e>SAUDE BELEZA E BEM ESTAR</e></ce>", 0)
'IMPRIMINDO A DECIMA SÉTIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sl>7</sl>", 0)


        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro, na impressão do Exemplo 3!", vbInformation, "Daruma DLL Framework"
            End If

End Sub

Private Sub MN_Exemplo4_Click()

FR_DUAL_menuExemplo4_comForumulario.Show (1)

End Sub

Private Sub MN_FecharDual_Click()

Unload Me 'Fechar Formulario

End Sub

Private Sub MN_iAcionarGaveta_DUAL_DarumaFramework_Click()

Dim iRetorno As Integer

        iRetorno = iAcionarGaveta_DUAL_DarumaFramework()
        If (iRetorno = 1) Then
           MsgBox "Gaveta aciona com sucesso.", vbInformation, "Daruma DLL Framework"
           Else
           MsgBox "Erro ao acionar a Gaveta", vbInformation, "Daruma DLL Framework"
        End If
   
End Sub

Private Sub MN_iAutenticarDocumento_DUAL_DarumaFramework_Click()

FR_DUAL_iAutenticarDocumento_DUAL_DarumaFramework.Show (1)

End Sub

Private Sub MN_iEnviarBMP_DUAL_DarumaFramework_Click()

Dim stCaminho As String
Dim iRetorno As Integer

    stCaminho = InputBox("Daruma DLL Framework", "Entre com o nome do logotipo a ser enviado:", "C:\logo.bmp")
    If (stCaminho <> "") Then
        iRetorno = iEnviarBMP_DUAL_DarumaFramework(stCaminho)
        If (iRetorno = 1) Then
           MsgBox "O envio do logotipo foi realizado com sucesso.", vbInformation, "Daruma DLL Framework"
           Else
           MsgBox "Erro ao enviar o Logotipo, ou a ação foi cancelada", vbInformation, "Daruma DLL Framework"
        End If
        End If

End Sub

Private Sub MN_iImprimirArquivo_DUAL_DarumaFramework_Click()

Dim stCaminho As String
Dim iRetorno As Integer

    stCaminho = InputBox("Daruma DLL Framework", "Entre com o nome do arquivo a ser impresso:", "C:\DarumaDLLFramework.txt")
    If (stCaminho <> "") Then
        iRetorno = iImprimirArquivo_DUAL_DarumaFramework(stCaminho)
        If (iRetorno = 1) Then
           MsgBox "Impressão realizada com sucesso.", vbInformation, "Daruma DLL Framework"
           Else
           MsgBox "Erro ao imprimir o arquivo, ou a ação foi cancelada", vbInformation, "Daruma DLL Framework"
        End If
        End If

End Sub

Private Sub MN_iImprimirTexto_DUAL_DarumaFramework_Click()

FR_DUAL_iImprimirTexto_DUAL_DarumaFramework.Show (1)

End Sub

Private Sub MN_regAguardar_Desabilitar_Click()

Dim iRetorno As Integer

  MN_regAguardar_Habilitar.Checked = False
  MN_regAguardar_Desabilitar.Checked = False
  iRetorno = regAguardarProcesso_DUAL_DarumaFramework("0")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regAguardar_Desabilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regAguardar_Habilitar_Click()

Dim iRetorno As Integer

  MN_regAguardar_Habilitar.Checked = False
  MN_regAguardar_Desabilitar.Checked = False
  iRetorno = regAguardarProcesso_DUAL_DarumaFramework("1")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regAguardar_Habilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regCodePageAutomatico_DUAL_DarumaFramework_Desabilitar_Click()

Dim iRetorno As Integer

  MN_regCodePageAutomatico_DUAL_DarumaFramework_Habilitar.Checked = False
  MN_regCodePageAutomatico_DUAL_DarumaFramework_Desabilitar.Checked = False
  iRetorno = regCodePageAutomatico_DUAL_DarumaFramework("0")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regCodePageAutomatico_DUAL_DarumaFramework_Desabilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_regCodePageAutomatico_DUAL_DarumaFramework_Habilitar_Click()

Dim iRetorno As Integer

  MN_regZeroCortado_DUAL_DarumaFramework_Habilitar.Checked = False
  MN_regZeroCortado_DUAL_DarumaFramework_Desabilitar.Checked = False
  iRetorno = regZeroCortado_DUAL_DarumaFramework("1")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regZeroCortado_DUAL_DarumaFramework_Habilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_regEnterFinal_Desabilitar_Click()

Dim iRetorno As Integer

  MN_regEnterFinal_Habilitar.Checked = False
  MN_regEnterFinal_Desabilitar.Checked = False
  iRetorno = regEnterFinal_DUAL_DarumaFramework("0")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regEnterFinal_Desabilitar.Checked = True
  Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regEnterFinal_Habilitar_Click()

Dim iRetorno As Integer

  MN_regEnterFinal_Habilitar.Checked = False
  MN_regEnterFinal_Desabilitar.Checked = False
  iRetorno = regEnterFinal_DUAL_DarumaFramework("1")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regEnterFinal_Habilitar.Checked = True
  Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regGaveta_AlteraPadrao_Click()

Dim iRetorno As Integer

  MN_regGaveta_Padrao.Checked = False
  MN_regGaveta_AlteraPadrao.Checked = False
  iRetorno = regModoGaveta_DUAL_DarumaFramework("1")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regGaveta_AlteraPadrao.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_regGaveta_Padrao_Click()

Dim iRetorno As Integer

  MN_regGaveta_Padrao.Checked = False
  MN_regGaveta_AlteraPadrao.Checked = False
  iRetorno = regModoGaveta_DUAL_DarumaFramework("0")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regGaveta_Padrao.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regLinhasGuilhotina_DUAL_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Número de linhas para habilitar a guilhotina (0 a 20):", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regLinhasGuilhotina_DUAL_DarumaFramework(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      End If
      
End Sub

Private Sub MN_regPortaComunicacao_DUAL_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Digita a Porta de Comunicação:", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regPortaComunicacao_DUAL_DarumaFramework(boTexto)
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

Private Sub MN_regTabulacao_DUAL_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Entre com a tabulação desejada ('05,10,15,20,25,35'):", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regTabulacao_DUAL_DarumaFramework(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração de sua tabulação realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a tabulação desejada, ou a ação foi cancelada.", vbInformation, "Daruma DLL Framework"
      End If
      End If


End Sub

Private Sub MN_regTermica_Desabilitar_Click()

Dim iRetorno As Integer

  MN_regTermica_Habilitar.Checked = False
  MN_regTermica_Desabilitar.Checked = False
  iRetorno = regTermica_DUAL_DarumaFramework("0")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regTermica_Desabilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regTermica_Habilitar_Click()

Dim iRetorno As Integer

  MN_regTermica_Habilitar.Checked = False
  MN_regTermica_Desabilitar.Checked = False
  iRetorno = regTermica_DUAL_DarumaFramework("1")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regTermica_Habilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If

End Sub

Private Sub MN_regVelocidade_DUAL_DarumaFramework_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Selecione a velocidade de comunicação com a impressora:", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regVelocidade_DUAL_DarumaFramework(boTexto)
          If ((iRetorno = 1) And _
          ((boTexto = "1200") Or _
           (boTexto = "2400") Or _
           (boTexto = "300") Or _
           (boTexto = "4800") Or _
           (boTexto = "57600") Or _
           (boTexto = "19200") Or _
           (boTexto = "38400") Or _
           (boTexto = "115200") Or _
           (boTexto = "9600"))) Then
            MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a Velocidade de Comunicação da Impressora.", vbInformation, "Daruma DLL Framework"
      End If
      End If

End Sub

Private Sub MN_regZeroCortado_DUAL_DarumaFramework_Desabilitar_Click()

Dim iRetorno As Integer

  MN_regZeroCortado_DUAL_DarumaFramework_Habilitar.Checked = False
  MN_regZeroCortado_DUAL_DarumaFramework_Desabilitar.Checked = False
  iRetorno = regZeroCortado_DUAL_DarumaFramework("0")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regZeroCortado_DUAL_DarumaFramework_Desabilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_regZeroCortado_DUAL_DarumaFramework_Habilitar_Click()

Dim iRetorno As Integer

  MN_regCodePageAutomatico_DUAL_DarumaFramework_Habilitar.Checked = False
  MN_regCodePageAutomatico_DUAL_DarumaFramework_Desabilitar.Checked = False
  iRetorno = regCodePageAutomatico_DUAL_DarumaFramework("1")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_regCodePageAutomatico_DUAL_DarumaFramework_Habilitar.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_rStatusDocumento_DUAL_DarumaFramework_Click()

Dim iRetorno As Integer

  iRetorno = rStatusDocumento_DUAL_DarumaFramework()

Select Case (iRetorno)
  
Case "0":     MsgBox "[0] - Documento não posicionado, favor verificar", vbInformation, "Daruma DLL Framework"
Case "1":     MsgBox "[1] - Documento posicionado", vbInformation, "Daruma DLL Framework"
Case "-27":     MsgBox "[-27] - Erro generico", vbInformation, "Daruma DLL Framework"

End Select
    



End Sub



Private Sub MN_rStatusGaveta_DUAL_DarumaFramework_Click()

Dim iStatusGaveta As Integer
Dim iRetorno As String

  iStatusGaveta = 0
  iRetorno = rStatusGaveta_DUAL_DarumaFramework(iStatusGaveta)

  If (iRetorno = 1) Then
  Select Case (iStatusGaveta)
  
Case 0:     MsgBox "[0] - Gaveta fechada", vbInformation, "Daruma DLL Framework"
Case 1:     MsgBox "[1] - Gaveta aberta", vbInformation, "Daruma DLL Framework"

End Select
    
    Else
    MsgBox "O Retorno foi igual a 0, ou seja nao houve comunicao com a DLL", vbInformation, "Daruma DLL Framework"
    End If

End Sub

Private Sub MN_rStatusImpressora_DUAL_DarumaFramework_Click()

Dim iRetorno As Integer

  iRetorno = rStatusImpressora_DUAL_DarumaFramework()

Select Case (iRetorno)
  
Case "0":     MsgBox "[0] - Impressora desligada", vbInformation, "Daruma DLL Framework"
Case "1":     MsgBox "[1] - Impressora OK", vbInformation, "Daruma DLL Framework"
Case "-27":     MsgBox "[-27] - Erro generico", vbInformation, "Daruma DLL Framework"
Case "-50":     MsgBox "[-50] - Impressora OFFLINE", vbInformation, "Daruma DLL Framework"
Case "-51":     MsgBox "[-51] - Impressora sem papel!", vbInformation, "Daruma DLL Framework"
Case "-52":     MsgBox "[-52] - Impressora inicializando", vbInformation, "Daruma DLL Framework"

End Select
    


End Sub

Private Sub MN_Testes_LoopingDoc_Click()

FR_DUAL_menuTestes_LoopingStatusDocumento.Show (1)

End Sub

Private Sub MN_Testes_LoopingStatus_Click()

FR_DUAL_menuTestes_LoopingStatus.Show (1)

End Sub
