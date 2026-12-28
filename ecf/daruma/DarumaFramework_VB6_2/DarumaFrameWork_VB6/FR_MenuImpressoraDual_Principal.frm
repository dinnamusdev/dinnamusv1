VERSION 5.00
Begin VB.Form FR_MenuImpressoraDual_Principal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   $"FR_MenuImpressoraDual_Principal.frx":0000
   ClientHeight    =   5160
   ClientLeft      =   5070
   ClientTop       =   3630
   ClientWidth     =   12810
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   12810
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   11280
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
         Top             =   840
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
         Picture         =   "FR_MenuImpressoraDual_Principal.frx":009D
         Top             =   240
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
   Begin VB.Menu MN_MRegistro 
      Caption         =   "Métodos para &Registro(Registry)"
      Begin VB.Menu MN_eDefinirProduto_Daruma 
         Caption         =   "Método eDefinirProduto_Daruma"
      End
      Begin VB.Menu MN_Metodo_regAlterarValor 
         Caption         =   "Método regAlterarValor_Daruma"
      End
      Begin VB.Menu MN_regRetornaValorChave_DarumaFramework 
         Caption         =   "Método regRetornaValorChave_DarumaFramework"
      End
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
      Begin VB.Menu MN_eBuscarPortaVelocidade_DUAL_DarumaFramework 
         Caption         =   "Método eBuscarPortaVelocidade_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_rStatusImpressora_DUAL_DarumaFramework 
         Caption         =   "Método rStatusImpressora_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_rStatusDocumento_DUAL_DarumaFramework 
         Caption         =   "Método rStatusDocumento_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_rStatusGaveta_DUAL_DarumaFramework 
         Caption         =   "Método rStatusGaveta_DUAL_DarumaFramework"
      End
      Begin VB.Menu consultastatusimpressoradual 
         Caption         =   "Método rConsultaStatusImpressora_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_rStatusGuilhotina_DUAL_DarumaFramework 
         Caption         =   "Método rStatusGuilhotina_DUAL_DarumaFramework"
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
      Begin VB.Menu MN_iImprimirBMP_DUAL_DarumaFramework 
         Caption         =   "Método iImprimirBMP_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_eGerarQrCodeArquivo_DUAL_DarumaFramework 
         Caption         =   "Método eGerarQrCodeArquivo_DUAL_DarumaFramework"
      End
      Begin VB.Menu MN_iConfigurarGuilhotina_DUAL_DarumaFramework 
         Caption         =   "Método iConfigurarGuilhotina_DUAL_DarumaFramework"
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
   Begin VB.Menu bobina 
      Caption         =   "&Bobina 35 Colunas"
      Begin VB.Menu exebuffer 
         Caption         =   "Exemplo 1 (Buffer)"
      End
      Begin VB.Menu exetabula 
         Caption         =   "Exemplo 2 (Tabulação)"
      End
      Begin VB.Menu exelinha 
         Caption         =   "Exemplo 3 (Linha-a-Linha)"
      End
      Begin VB.Menu testecomp 
         Caption         =   "Teste Completo em Buffer"
      End
      Begin VB.Menu testelinha 
         Caption         =   "Teste Completo Linha-a-Linha"
      End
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

Private Sub Command1_Click()
iRetorno = iImprimirTexto_DUAL_DarumaFramework("teste<l><l><ean8>1234567</ean8><l>", 0)
MsgBox (CStr(iRetorno))
End Sub

Private Sub consultastatusimpressoradual_Click()

Dim Str_Indice As String
Dim Str_Tipo As String
Dim Str_Retorno As String


   Str_Retorno = Space(32)
   Str_Indice = InputBox("Entre com o índice desejado: (1-8)", "DarumaFramework", "1")

   If (Str_Indice = "") Then
         MsgBox ("indice não pode ficar em branco")
        Else
        Str_Tipo = InputBox("Entre com o tipo da informação desejada:  (0 - para receber valores, 1- para receber texto)", "DarumaFramework", "1")
        End If
    
    If (Str_Tipo = "") Then
      MsgBox ("Tipo não pode ficar em branco")
    Else
    iRetorno = rConsultaStatusImpressora_DUAL_DarumaFramework(Str_Indice, Str_Tipo, Str_Retorno)
       MsgBox ("Status da Impressora = " + Str_Retorno)
       End If
            
       If (iRetorno = 1) Then
       MsgBox ("Consulta de status realizada com sucesso!")
       Else
            MsgBox ("Erro ao realizar consulta de status! " + CStr(iRetorno))
          End If
End Sub
          

Private Sub exebuffer_Click()

Dim iRetorno As Integer
'Dim codbar As String

iRetorno = iImprimirTexto_DUAL_DarumaFramework("<bmp></bmp><l></l><l></l><l></l>" + _
"<tc>~</tc><l></l>" + _
"<ce><e><b>CENTRO DE DANÇA <l></l>FLASH</b></e></ce>" + _
"<l></l><tc>~</tc><l>" + _
"<c>Rua: XV de Novembro N 785 Centro SP BR</c><l></l>" + _
"<c>Fone: 6234-5678     Fax:6324-5678</c><l></l>" + _
"Data: <dt></dt>    Hora: <hr></hr><l></l>" + _
"Pedido:00069 Cliente:00013<l></l>" + _
"Atividades Escolhidas:<l></l>" + _
"SAMBA+BOLERO+FORRÓ<l></l>" + _
"Valor: 55,00<l></l>" + _
"Vencimento: 10-03-05<l></l>" + _
"<c>O não pagamento implica no<l></l>" + _
"cancelamento da vaga </c><l></l>" + _
"<c>Início dia 01 de Fevereiro as 17:30hr</c><l></l>" + _
"Venha Dançar!!!<l></l>" + _
"Samba,Bolero,Soltinho,Forró,Zouk<l></l>" + _
"<ean13>123456789012</ean13><l></l>" + _
"<upc-a><cbv><txt>12345678912</txt></cbv></upc-a><l></l>" + _
"<msi><txt>1234567890</txt></msi><l></l>" + _
"<upc-a><w3><h120>12345678912</h120></w3></upc-a><l></l>" + _
"<code93><txt>12345678A-B-Z-F&</txt></code93><l></l>" + _
"<ean8><txt>1234567</txt></ean8><l></l>" + _
"<code128><txt>123456789123-A-B-*_%-&</txt></code128><l></l>" + _
"<code39><cbv><w3><h120><txt>12345678A-B-Z*F-E-H*</txt></h120></w3></cbv></code39><sl>05</sl>", 0)

'IMPRIMINDO A DECIMA SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sl>7</sl><sn></sn>", 0)

'iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ean13>123456789012</ean13> <l><l><pdf>12345</pdf><l><l><upc-a>12345678901</upc-a><l><l><code11>12345678901</code11><l><l><msi>123456789</msi>;<l><l><codabar>CODABAR</codabar><l><l><code93>CODE 93</code93><l><l><code39>CODE 39</code39><l><l><l>", 0)
'codbar = "<ean8><w3>1234567</w3></ean8>"
'iRetorno = iImprimirTexto_DUAL_DarumaFramework(Chr$(codbar), 0)
        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!"
            Else
            MsgBox "Erro, na impressão do Exemplo 1!", vbInformation, "Daruma DLL Framework"
            End If
            


End Sub

Private Sub exelinha_Click()
Dim iRetorno As Integer

iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>#</tc>", 0)
'IMPRIMINDO A PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e>  ACADEMIA NEW</e>", 0)
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e>    SPORTS</e>", 0)
'IMPRIMINDO A SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<i>Rua Nossa Senhora da Luz</i>, 350", 0)
'IMPRIMINDO A TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<i>Jardim Social - Curitiba - PR</i>", 0)
'IMPRIMINDO A QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("CNPJ 04.888.968/0001-79<l></l>", 0)
'IMPRIMINDO A QUINTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>#</tc><l></l>", 0)
'IMPRIMINDO A SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<i><dt></dt><i>", 0)
'IMPRIMINDO A SÉTIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>Recibo nr.258963<l></l>", 0)
'IMPRIMINDO A OITAVA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Nome : </c><b>ELAINE MARIA</b><sp>3</sp>(545)<l></l>", 0)
'IMPRIMINDO A NONA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Plano : </c><b>MUSCULAÇÃO NOTURNO</b><sp>3</sp>(5)<l></l>", 0)
'IMPRIMINDO A DECIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e>VALOR PAGO : 45,00</e>", 0)
'IMPRIMINDO A DECIMA PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Ref. ao período de 03/04/12 até 03/05/12</c><l></l>", 0)
'IMPRIMINDO A DECIMA SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>Obs: MENSALIDADE</c><l></l>", 0)
'IMPRIMINDO A DECIMA TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>_</tc><l></l>", 0)
'IMPRIMINDO A DECIMA QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e>WWW.ACADEMIA.COM</e>", 0)
'IMPRIMINDO A DECIMA QUINTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tc>_</tc><l></l>", 0)
'IMPRIMINDO A DECIMA SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e>SAUDE BELEZA E</e>", 0)
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e>BEM ESTAR</e>", 0)
'IMPRIMINDO A DECIMA SÉTIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sl>4</sl>", 0)


        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro, na impressão do Exemplo 3!", vbInformation, "Daruma DLL Framework"
            End If

End Sub

Private Sub exetabula_Click()
Dim iRetorno As Integer

iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b>FRAB<tb>Ano<tb>Modelo<tb>Valor<tb>Cor</b>", 0)
'IMPRIMINDO A PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>2000<tb>Corsa<tb>12.000<tb>Azul", 0)
'IMPRIMINDO A SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Ford<tb>2005<tb>Fiesta<tb>14.000<tb>Azul", 0)
'IMPRIMINDO A TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1998<tb>Uno<tb>9.000<tb>Azul", 0)
'IMPRIMINDO A QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1997<tb>Vectra<tb>18.000<tb>Azul", 0)
'IMPRIMINDO A QUINTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1999<tb>Tigra<tb>17.000<tb>Azul", 0)
'IMPRIMINDO A SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Ford<tb>2001<tb>Ka<tb>5.000<tb>Azul", 0)
'IMPRIMINDO A SÉTIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1998<tb>Corsa<tb>10.000<tb>Azul", 0)
'IMPRIMINDO A OITAVA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1996<tb>Fiurino<tb>6.000<tb>Azul", 0)
'IMPRIMINDO A NONA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("WV<tb>1979<tb>Fusca<tb>3.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1996<tb>Vectra<tb>16.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1985<tb>Fiat147<tb>3.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Hond<tb>2003<tb>Civic<tb>28.000<tb>Azul", 0)
'IPRIMINDO A DECIMA TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1999<tb>Palio<tb>12.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>2003<tb>Celta<tb>17.000<tb>Azul<sl>7</sl>", 0)


        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro, na impressão do Exemplo 2!", vbInformation, "Daruma DLL Framework"
            End If
End Sub



Private Sub MN_eBuscarPortaVelocidade_DUAL_DarumaFramework_Click()
iRetorno = eBuscarPortaVelocidade_DUAL_DarumaFramework()
  
  If (iRetorno = 1) Then
      MsgBox "Impressora encontrada.", vbInformation, "Daruma DLL Framework"
  
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
End Sub

Private Sub MN_eDefinirProduto_Daruma_Click()

Dim iRetorno As Integer
Dim str_produto As String

sProduto = "DUAL"
  
  iRetorno = regCodePageAutomatico_DUAL_DarumaFramework("Str_Produto")
  
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
  
      Else
      
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
      
End Sub

Private Sub MN_eGerarQrCodeArquivo_DUAL_DarumaFramework_Click()
Dim stCaminho As String
Dim iRetorno As Integer
Dim sDados As String

    stCaminho = InputBox("Entre com o nome do bmp a ser impresso:", "Daruma DLL Framework", "C:\imagem.bmp")
    If (stCaminho <> "") Then
        sDados = InputBox("Entre com o codigo do QrCode:", "Daruma DLL Framework", "www.desenvolvedoresdaruma.com.br")
        If (sDados <> "") Then
        iRetorno = eGerarQrCodeArquivo_DUAL_DarumaFramework(stCaminho, sDados)
            If (iRetorno = 1) Then
            MsgBox "QrCode gerado com sucesso!", vbInformation, "Daruma DLL Framework"
            Else
            Select Case (iRetorno)
            Case "0":     MsgBox "[0] - Impressora desligada!", vbInformation, "Daruma DLL Framework"
            Case "-99":   MsgBox "[-99] - Método não executado, parâmetro inválido.", vbInformation, "Daruma DLL Framework"
            End Select
            End If
        Else
        MsgBox "Operação cancelada!", vbInformation, "Daruma DLL Framework"
        End If
    Else
    MsgBox "Operação cancelada!", vbInformation, "Daruma DLL Framework"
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

Private Sub MN_iConfigurarGuilhotina_DUAL_DarumaFramework_Click()
Dim iHabilitar As Integer
Dim iQtdeLinha As Integer
Dim sHabilitar As String
Dim sQtdLinha As String
Dim iRetorno As Integer

sHabilitar = InputBox("Informe:0 para desabilitar, 1 para habilitar.", "Daruma DLL Framework", "1")

If (sHabilitar = "") Then
    MsgBox ("Método não enviado!")
    Else
    sQtdLinha = InputBox("Informe o numero de linhas para corte:", "Daruma DLL Framework", "10")


    If (sQtdLinha = "") Then
      MsgBox ("Método não enviado!")
        Else
        iHabilitar = CInt(sHabilitar)
        iQtdeLinha = CInt(sQtdLinha)
        iRetorno = iConfigurarGuilhotina_DUAL_DarumaFramework(iHabilitar, iQtdeLinha)
        If (iRetorno = 1) Then
           MsgBox "Guilhotina Configurada.", vbInformation, "Daruma DLL Framework"
           Else
           MsgBox "Erro ao enviar o método, ou a ação foi cancelada", vbInformation, "Daruma DLL Framework"
        End If
    End If
End If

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

    stCaminho = InputBox("Entre com o nome do arquivo a ser impresso:", "Daruma DLL Framework", "C:\DarumaDLLFramework.txt")
    If (stCaminho <> "") Then
        iRetorno = iImprimirArquivo_DUAL_DarumaFramework(stCaminho)
        If (iRetorno = 1) Then
           MsgBox "Impressão realizada com sucesso.", vbInformation, "Daruma DLL Framework"
           Else
           MsgBox "Erro ao imprimir o arquivo, ou a ação foi cancelada", vbInformation, "Daruma DLL Framework"
        End If
        End If

End Sub

Private Sub MN_iImprimirBMP_DUAL_DarumaFramework_Click()

Dim stCaminho As String
Dim iRetorno As Integer

    stCaminho = InputBox("Entre com o nome do bmp a ser impresso:", "Daruma DLL Framework", "C:\imagem.bmp")
    If (stCaminho <> "") Then
        iRetorno = iImprimirBMP_DUAL_DarumaFramework(stCaminho)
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

Private Sub MN_Metodo_regAlterarValor_Click()
Dim Str_Valor_Produto_Chave As String
Dim Str_Produto_Chave As String
   
    Str_Produto_Chave = InputBox("Entre com o Path e a chave:", "Daruma Framework", "DUAL\Auditoria")
    Str_Valor_Produto_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "1")
    
      If (Str_Produto_Chave = "") Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regAlterarValor_Daruma(Str_Produto_Chave, Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          MsgBox (Str_Produto_Chave + "=" + Str_Valor_Produto_Chave)
      End If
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

Private Sub MN_rStatusGuilhotina_DUAL_DarumaFramework_Click()
Dim iRetorno As Integer
iRetorno = rStatusGuilhotina_DUAL_DarumaFramework()
  
   If (iRetorno = 1) Then
            MsgBox "Guilhotina Habilitada!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Guilhotina Desabilitada!", vbInformation, "Daruma DLL Framework"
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

Private Sub testecomp_Click()
Dim iRetorno As Integer


  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><e><b>BUFFER COMPLETO</e></b>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l></l><e>DATA:<dt></dt></e><l></l><e>Hora:<hr></hr></e><l></l><ce>Anvançando 5 Linhas</ce><sl>5</sl>" + _
        "Inserindo<sp>5</sp>5 espaços em Branco<l><l><l>Formatação Normal<l><n>DARUMA AUTOMAÇÃO!!</n><l><l><l>NEGR+ITAL+SUBL+EXPAND<l><b><i><s><e>DARUMA AUTOMAÇÃO!!</b></i></s></e><l><l><l>" + _
        "<n><ce>NEGR+ITAL+SUBL+CONDENSADO</ce></n><l><b><i><s><c>DARUMA AUTOMAÇÃO!!</b></i></s></c><l><l><l><ce>NEGR+ITAL+SUBL+NORMAL</ce><l><b><i><s><n>DARUMA AUTOMAÇÃO!!</b></i></s></n><l><l><l>" + _
        "<ce>EXPANDIDO</ce><l><e>DARUMA AUTOMAÇÃO!!</e><l><l><l><ce>CONDENSADO</ce><l><c>DARUMA AUTOMAÇÃO!!</c><l><l><l><ce>NEGRITO+EXPANDIDO</ce><l><b><e>DARUMA AUTOMAÇÃO!!</b></e><l><l><l>" + _
        "<ce>Itálico+EXPANDIDO</ce><l><i><e>DARUMA AUTOMAÇÃO!!</i></e><l><l><l><ce>SUBLINHADO+EXPANDIDO</ce><l><s><e>DARUMA AUTOMAÇÃO!!</s></e><l><l><l><ce>NEGRITO+CONDENSADO</ce><l><b><c>DARUMA AUTOMAÇÃO!!</b></c><l><l><l>" + _
        "<ce>Itálico+CONDENSADO</ce><l><i><c>DARUMA AUTOMAÇÃO!!</i></c><l><l><l><ce>SUBLINHADO+CONDENSADO</ce><l><s><c>DARUMA AUTOMAÇÃO!!</s></c><l><l><l><ce>NEGRITO+NORMAL</ce><l><b><n>DARUMA AUTOMAÇÃO!!</b></n><l><l><l><sp>06</sp>", 0)
       

        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro ao realizar a impressão do BUFFER!", vbInformation, "Daruma DLL Framework"
            End If

End Sub

Private Sub testelinha_Click()
Dim iRetorno As Integer


  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sn><l><s>Teste com Formatação DHTM</s>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b>Estes são os carácteres que</b>", 0)
   iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b>você poderá utilizar</b>", 0)
    iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b>Você poderá a qualquer monento</b>", 0)
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b>combinar as formatações!!</b>", 0)
 
  
  
  
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<b>><</b>> Para sinalizar Negrito</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<i>><</i>> Para sinalizar Itálico</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<s>><</s>> Para sinalizar Sublinhado</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<e>><</e>> Para sinalizar Expandido</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<c>><</c>> Para sinalizar Condensado</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<n>><</n>> Para sinalizar Normal</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<l>><</l>> Para Saltar Uma Linha</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<fe>><</fe>> Ativa o Modo fonte Elite</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<ad>><</ad>> Para alinhar a direita</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<ft>>n1,..,n6<</ft>> habilitar tabulação</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<tb>><</tb>>Saltar até proxima tabulação</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<sl>>NN<</sl>> Para Saltar Várias Linhas</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<tc>>C<</tc>>Riscar Linha</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>com Carácter Específico</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<ce>><</ce>> Para Centralizar</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<dt>><</dt>> Para Imprimir Data Atual</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<hr>><</hr>> Para Imprimir Hora Atual</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<sp>>NN<</sp>> Inserir NN Espaços</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><em Branco</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<sn>><</sn>> Sinal Sonoro, Apitar</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<g>><</g>> Abre a Gaveta</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c><<a>><</a>> Aguardar Término da Impressão</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><tc>_</tc><tc>_</tc>", 0)
  
  
  
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b>FRAB<tb>Ano<tb>Modelo<tb>Valor<tb>Cor</b>", 0)
'IMPRIMINDO A PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>2000<tb>Corsa<tb>12.000<tb>Azul", 0)
'IMPRIMINDO A SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Ford<tb>2005<tb>Fiesta<tb>14.000<tb>Azul", 0)
'IMPRIMINDO A TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1998<tb>Uno<tb>9.000<tb>Azul", 0)
'IMPRIMINDO A QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1997<tb>Vectra<tb>18.000<tb>Azul", 0)
'IMPRIMINDO A QUINTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1999<tb>Tigra<tb>17.000<tb>Azul", 0)
'IMPRIMINDO A SEXTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Ford<tb>2001<tb>Ka<tb>5.000<tb>Azul", 0)
'IMPRIMINDO A SÉTIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1998<tb>Corsa<tb>10.000<tb>Azul", 0)
'IMPRIMINDO A OITAVA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1996<tb>Fiurino<tb>6.000<tb>Azul", 0)
'IMPRIMINDO A NONA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("WV<tb>1979<tb>Fusca<tb>3.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>1996<tb>Vectra<tb>16.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA PRIMEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1985<tb>Fiat147<tb>3.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA SEGUNDA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Hond<tb>2003<tb>Civic<tb>28.000<tb>Azul", 0)
'IPRIMINDO A DECIMA TERCEIRA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("Fiat<tb>1999<tb>Palio<tb>12.000<tb>Azul", 0)
'IMPRIMINDO A DECIMA QUARTA LINHA
iRetorno = iImprimirTexto_DUAL_DarumaFramework("GM<tb>2003<tb>Celta<tb>17.000<tb>Azul<sl>7</sl>", 0)

 iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l></l><e>DATA:<dt></dt></e><l></l><e>Hora:<hr></hr></e><l></l><ce>Anvançando 5 Linhas</ce><sl>5</sl>" + _
        "Inserindo<sp>5</sp>5 espaços em Branco<l><l><l>Formatação Normal<l><n>DARUMA AUTOMAÇÃO!!</n><l><l><l>NEGR+ITAL+SUBL+EXPAND<l><b><i><s><e>DARUMA AUTOMAÇÃO!!</b></i></s></e><l><l><l>" + _
        "<n><ce>NEGR+ITAL+SUBL+CONDENSADO</ce></n><l><b><i><s><c>DARUMA AUTOMAÇÃO!!</b></i></s></c><l><l><l><ce>NEGR+ITAL+SUBL+NORMAL</ce><l><b><i><s><n>DARUMA AUTOMAÇÃO!!</b></i></s></n><l><l><l>" + _
        "<ce>EXPANDIDO</ce><l><e>DARUMA AUTOMAÇÃO!!</e><l><l><l><ce>CONDENSADO</ce><l><c>DARUMA AUTOMAÇÃO!!</c><l><l><l><ce>NEGRITO+EXPANDIDO</ce><l><b><e>DARUMA AUTOMAÇÃO!!</b></e><l><l><l>" + _
        "<ce>Itálico+EXPANDIDO</ce><l><i><e>DARUMA AUTOMAÇÃO!!</i></e><l><l><l><ce>SUBLINHADO+EXPANDIDO</ce><l><s><e>DARUMA AUTOMAÇÃO!!</s></e><l><l><l><ce>NEGRITO+CONDENSADO</ce><l><b><c>DARUMA AUTOMAÇÃO!!</b></c><l><l><l>" + _
        "<ce>Itálico+CONDENSADO</ce><l><i><c>DARUMA AUTOMAÇÃO!!</i></c><l><l><l><ce>SUBLINHADO+CONDENSADO</ce><l><s><c>DARUMA AUTOMAÇÃO!!</s></c><l><l><l><ce>NEGRITO+NORMAL</ce><l><b><n>DARUMA AUTOMAÇÃO!!</b></n><l><l><l><sp>06</sp>", 0)
       
  
  
  


        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro ao realizar a impressão das TAGS!", vbInformation, "Daruma DLL Framework"
            End If

End Sub
