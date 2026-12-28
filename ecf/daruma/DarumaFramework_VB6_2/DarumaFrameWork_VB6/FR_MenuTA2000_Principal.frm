VERSION 5.00
Begin VB.Form FR_MenuTA2000_Principal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Painel de Simulação do TA2000"
   ClientHeight    =   7995
   ClientLeft      =   3255
   ClientTop       =   1830
   ClientWidth     =   14280
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   14280
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FR_Tags_TA2000 
      Caption         =   "Principais TAG's:                                -Caso solicite informacoes sobre todas as TAG's verificar em nosso HELP."
      Height          =   5025
      Left            =   0
      TabIndex        =   7
      Top             =   3000
      Width           =   11140
      Begin VB.Label LB_imprimir 
         AutoSize        =   -1  'True
         Caption         =   "<imprimir></imprimir> - Esta tag permite escrever no Display."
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
         Left            =   120
         TabIndex        =   30
         Top             =   4680
         Width           =   5490
      End
      Begin VB.Label LB_combo 
         AutoSize        =   -1  'True
         Caption         =   "<combo></combo> - Esta tag permite realizar inumeras funções numa unica vez."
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
         Left            =   120
         TabIndex        =   25
         Top             =   3960
         Width           =   7110
      End
      Begin VB.Label LB_getdadocampo 
         AutoSize        =   -1  'True
         Caption         =   "<getdadocampo></getdadocampo> - Esta tag permite armazenar o dado de um campo selecionado."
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
         Left            =   120
         TabIndex        =   24
         Top             =   4200
         Width           =   8730
      End
      Begin VB.Label LB_getdadocombo 
         AutoSize        =   -1  'True
         Caption         =   "<getdadocombo></getdadocombo> - Esta tag permite armazenar os dados de um combo selecionado."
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
         Left            =   120
         TabIndex        =   23
         Top             =   4440
         Width           =   8910
      End
      Begin VB.Label LB_encerrar 
         AutoSize        =   -1  'True
         Caption         =   "<encerrar></encerrar> - Esta tag permite que o usuário encerre ou finalize uma sessão na maquina."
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
         Left            =   120
         TabIndex        =   22
         Top             =   3720
         Width           =   8775
      End
      Begin VB.Label LB_setfocus 
         AutoSize        =   -1  'True
         Caption         =   "<setfocus></setfocus> - Esta tag permite 'focar' o campo selecionado."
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
         Left            =   120
         TabIndex        =   21
         Top             =   3480
         Width           =   6135
      End
      Begin VB.Label LB_pos 
         AutoSize        =   -1  'True
         Caption         =   "<pos></pos> - Esta tag permite posicionar o cursor do Display na linha ou coluna desejada."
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
         Left            =   120
         TabIndex        =   20
         Top             =   3240
         Width           =   7995
      End
      Begin VB.Label LB_modocursor_2 
         AutoSize        =   -1  'True
         Caption         =   "atraente ao usuário ou/ao seu desenvolvimento."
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
         Left            =   3000
         TabIndex        =   19
         Top             =   3000
         Width           =   4170
      End
      Begin VB.Label LB_modocursor 
         AutoSize        =   -1  'True
         Caption         =   "<modocursor></modocursor> - Esta tag permite configurar o Display do modo em qual será mas "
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
         Left            =   120
         TabIndex        =   18
         Top             =   2760
         Width           =   8520
      End
      Begin VB.Label LB_menu 
         AutoSize        =   -1  'True
         Caption         =   "<menu></menu> - Esta tag permite criar menu dinâmicos para uso no Display do TA2000."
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
         Left            =   120
         TabIndex        =   17
         Top             =   2520
         Width           =   7890
      End
      Begin VB.Label LB_Limpar 
         AutoSize        =   -1  'True
         Caption         =   "<limpar></limpar> - Esta tag permite limpar o cursor do Display na determinada linha selecionada."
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
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   2280
         Width           =   8625
      End
      Begin VB.Label LB_edicao_2 
         Caption         =   "onde poderão ser filtrados e/ou editados."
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
         Index           =   0
         Left            =   2160
         TabIndex        =   15
         Top             =   2040
         Width           =   3555
      End
      Begin VB.Label LB_edicao 
         AutoSize        =   -1  'True
         Caption         =   "<edicao></edicao> - Esta tag permite enviar dados formatados ao display do TA2000, "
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
         Index           =   1
         Left            =   120
         TabIndex        =   14
         Top             =   1800
         Width           =   7560
      End
      Begin VB.Label LB_Campo_2 
         AutoSize        =   -1  'True
         Caption         =   "O campo pode aceitar até todos os tipos de formatados, sendo letras ou números."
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
         Left            =   2160
         TabIndex        =   13
         Top             =   1560
         Width           =   7080
      End
      Begin VB.Label LB_campo 
         AutoSize        =   -1  'True
         Caption         =   "<campo></campo> - Esta tag permite criar um campo onde é possível editar, a partir da ultima posição do cursor. "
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
         Index           =   2
         Left            =   120
         TabIndex        =   12
         Top             =   1320
         Width           =   10020
      End
      Begin VB.Label LB_c 
         AutoSize        =   -1  'True
         Caption         =   "<c></c> - Esta tag permite centralizar o texto na linha selecionada no Display."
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
         Index           =   1
         Left            =   120
         TabIndex        =   11
         Top             =   1080
         Width           =   6840
      End
      Begin VB.Label LB_apagar 
         AutoSize        =   -1  'True
         Caption         =   "<apagar></apagar> - Esta tag permite apagar o texto que antecede ao Cursor."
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
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   840
         Width           =   6930
      End
      Begin VB.Label LB_ae 
         AutoSize        =   -1  'True
         Caption         =   "<ae></ae> - Esta tag permite alinhar ao lado esquerdo o texto na linha selecionada no Display."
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
         Index           =   1
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   8310
      End
      Begin VB.Label LB_ad 
         AutoSize        =   -1  'True
         Caption         =   "<ad></ad> - Esta tag permite alinhar ao lado direito o texto na linha selecionada no Display."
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
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   8055
      End
   End
   Begin VB.PictureBox PIC_TA2000 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      DrawStyle       =   5  'Transparent
      ForeColor       =   &H80000008&
      Height          =   8055
      Left            =   11160
      ScaleHeight     =   8025
      ScaleWidth      =   3105
      TabIndex        =   1
      Top             =   0
      Width           =   3135
      Begin VB.Label LB_0800 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0800 770 33 20"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   720
         TabIndex        =   32
         Top             =   3000
         Width           =   1665
      End
      Begin VB.Label LB_duvidas 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Duvidas? Ligue Gratuito!"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   31
         Top             =   2640
         Width           =   2670
      End
      Begin VB.Label LB_DLL_TA2000 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DLL: DarumaFramework.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   2940
      End
      Begin VB.Label LB_Trabalhando 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trabalhando o TA2000"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   2805
      End
      Begin VB.Image I_DCC_TA2000 
         Height          =   1200
         Left            =   360
         Picture         =   "FR_MenuTA2000_Principal.frx":0000
         Top             =   6000
         Width           =   2790
      End
   End
   Begin VB.PictureBox PIC_PainelTA2000 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2895
      Left            =   0
      ScaleHeight     =   2865
      ScaleWidth      =   11145
      TabIndex        =   0
      Top             =   0
      Width           =   11175
      Begin VB.CommandButton BT_Limpar 
         Caption         =   "Limpar"
         Height          =   375
         Left            =   6600
         TabIndex        =   29
         Top             =   1680
         Width           =   1695
      End
      Begin VB.CommandButton BT_Enviar 
         Caption         =   "Enviar Comandos"
         Height          =   375
         Left            =   4800
         TabIndex        =   28
         Top             =   1680
         Width           =   1695
      End
      Begin VB.TextBox TB_Resultado 
         Height          =   315
         Left            =   1920
         TabIndex        =   27
         Top             =   1080
         Width           =   8175
      End
      Begin VB.TextBox TB_Comando 
         Height          =   315
         Left            =   1920
         TabIndex        =   26
         Top             =   600
         Width           =   8175
      End
      Begin VB.CommandButton BT_FecharTA2000 
         Caption         =   "Fechar"
         Height          =   375
         Index           =   0
         Left            =   8400
         TabIndex        =   6
         Top             =   1680
         Width           =   1695
      End
      Begin VB.Label LB_Resultado 
         AutoSize        =   -1  'True
         Caption         =   "Resultado:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   480
         TabIndex        =   5
         Top             =   1080
         Width           =   1320
      End
      Begin VB.Label LB_Comando 
         AutoSize        =   -1  'True
         Caption         =   "Comando:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   555
         TabIndex        =   4
         Top             =   600
         Width           =   1335
      End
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
   Begin VB.Menu MN_MetodosRegistro 
      Caption         =   "&Métodos para Registro(Registry)"
      Begin VB.Menu MN_regAuditoria_TA2000_Daruma 
         Caption         =   "Método regAuditoria_TA2000_Daruma"
         Begin VB.Menu MN_DesativarAuditoria 
            Caption         =   "0 - Desativar"
         End
         Begin VB.Menu MN_AtivarAuditoria 
            Caption         =   "1 - Ativar"
         End
      End
      Begin VB.Menu MN_regMensagemBoasVindasLinha1_TA2000_Daruma 
         Caption         =   "Método regMensagemBoasVindasLinha1_TA2000_Daruma"
      End
      Begin VB.Menu MN_regMensagemBoasVindasLinha2_TA2000_Daruma 
         Caption         =   "Método regMensagemBoasVindasLinha2_TA2000_Daruma"
      End
      Begin VB.Menu MN_regMarcadorOpcao_TA2000_Daruma 
         Caption         =   "Método regMarcadorOpcao_TA2000_Daruma"
      End
      Begin VB.Menu MN_regMascara_TA2000_Darum 
         Caption         =   "Método regMascara_TA2000_Daruma"
      End
      Begin VB.Menu MN_regMascaraLetra_TA2000_Daruma 
         Caption         =   "Método regMascaraLetra_TA2000_Daruma"
      End
      Begin VB.Menu MN_regMascaraNumero_TA2000_Daruma 
         Caption         =   "Método regMascaraNumero_TA2000_Daruma"
      End
      Begin VB.Menu MN_regMascaraEco_TA2000_Daruma 
         Caption         =   "Método regMascaraEco_TA2000_Daruma"
      End
   End
   Begin VB.Menu MN_Exemplos 
      Caption         =   "&Exemplo Práticos"
      Begin VB.Menu MN_ImprimirTexto 
         Caption         =   "Imprimir Texto"
      End
      Begin VB.Menu MN_LimparDisplay 
         Caption         =   "Limpar Display"
      End
      Begin VB.Menu MN_Edicao 
         Caption         =   "Edição"
      End
      Begin VB.Menu MN_CriarMenu 
         Caption         =   "Criar Menu"
      End
      Begin VB.Menu MN_Mascaras 
         Caption         =   "Máscaras"
      End
      Begin VB.Menu MN_Encerrar 
         Caption         =   "Encerrar"
      End
      Begin VB.Menu MN_Combo 
         Caption         =   "Combo"
      End
      Begin VB.Menu MN_GetDadoCampo 
         Caption         =   "Get Dado Campo"
      End
   End
   Begin VB.Menu MN_FecharTA2000 
      Caption         =   "&Fechar Janela"
   End
End
Attribute VB_Name = "FR_MenuTA2000_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Enviar_Click()

Dim iRetorno As Integer
Dim szRetorno As String


szRetorno = Space(81)

iRetorno = iEnviarDadosFormatados_TA2000_Daruma(TB_Comando.Text, szRetorno)
If (iRetorno = 1) Then
    TB_Resultado.Text = szRetorno
    MsgBox "Dados enviados com sucesso:" + szRetorno, vbInformation, "Daruma DLL Framework"
  Else
    MsgBox "Erro no envio dos dados", vbInformation, "Daruma DLL Framework"
   
End If

End Sub


Private Sub BT_FecharTA2000_Click(Index As Integer)

Unload Me 'Fechar Formulario

End Sub

Private Sub BT_Limpar_Click()

TB_Comando.Text = ""
TB_Resultado.Text = ""

End Sub

Private Sub LB_ad_Click(Index As Integer)

'Dim Texto As String


'Texto = "Ex: Alinha a direita o texto na linha 2 do display." + Chr(13) + Chr(10) + _
         "<ad>" + Chr(13) + Chr(10) + _
         "  <texto>Daruma</texto>" + Chr(13) + Chr(10) + _
         "  <linha> 2 </linha>" + Chr(13) + Chr(10) + _
         "</ad>"

'LB_ad(0).ToolTipText = Texto
'LB_ad(0).ShowWhatsThis



End Sub

Private Sub LB_ae_Click(Index As Integer)

'Dim Texto As String

'Texto = "Ex: Alinha a esquerda o texto na linha 2 do display." + Chr(13) + Chr(10) + _
          "<ae>" + Chr(13) + Chr(10) + _
          "  <texto>Daruma</texto>" + Chr(13) + Chr(10) + _
          "  <linha> 2 </linha>" + Chr(13) + Chr(10) + _
          "</ae>"

'LB_ae(1).ToolTipText = Texto
'LB_ae(1).ShowWhatsThis

End Sub

Private Sub LB_apagar_Click(Index As Integer)

'Dim Texto As String

'Texto = "Ex: Apaga o caractere que antecede o cursor do display." + Chr(13) + Chr(10) + _
         "<apagar></apagar>"

'LB_apagar(0).ToolTipText = Texto
'LB_apagar(0).ShowWhatsThis

End Sub

Private Sub LB_c_Click(Index As Integer)

'Dim Texto As String

'Texto = "Ex: Centraliza o texto Daruma na linha 2 do display." + Chr(13) + Chr(10) + _
         "<c>" + Chr(13) + Chr(10) + _
         "  <texto>Daruma</texto>" + Chr(13) + Chr(10) + _
         "  <linha> 2 </linha>" + Chr(13) + Chr(10) + _
         "</c>"
    
'LB_c(1).ToolTipText = Texto
'LB_c(1).ShowWhatsThis

End Sub

Private Sub LB_campo_Click(Index As Integer)

'Dim Texto As String

'Texto = "Ex: Cria um campo com as seguintes caracteristicas." + Chr(13) + Chr(10) + _
         "<campo>" + Chr(13) + Chr(10) + _
         "  <valor>nome:</valor>          //imprime o texto 'nome:'" + Chr(13) + Chr(10) + _
         "  <tipo> 1 </tipo>              //aceita apenas numeros" + Chr(13) + Chr(10) + _
         "  <linha> 2 </linha>            //posiciona na linha 2" + Chr(13) + Chr(10) + _
         "  <coluna> 20 </coluna>         //posiciona na coluna 20" + Chr(13) + Chr(10) + _
         "  <tamanho> 15 </tamanho>       //o tamanho do campo sera 15" + Chr(13) + Chr(10) + _
         "</campo>" + Chr(13) + Chr(10) + _
         "<setfocus>1</setfocus>              //ativa o campo"

'LB_campo(2).ToolTipText = Texto
'LB_campo(2).ShowWhatsThis

End Sub

Private Sub LB_combo_Click()

'Dim Texto As String

'Texto = "Ex: Exemplo de Combo." + Chr(13) + Chr(10) + _
          "<combo>" + Chr(13) + Chr(10) + _
          "  <linha>1</linha>             //linha 1" + Chr(13) + Chr(10) + _
          "  <coluna>15</coluna>          //coluna 15" + Chr(13) + Chr(10) + _
          "  <tamanho>10</tamanho>        //o tamanho do combo será 10" + Chr(13) + Chr(10) + _
          "  <opcao1>nome</opcao1>        //a primeira opção será nome" + Chr(13) + Chr(10) + _
          "  <opcao2>fone</opcao2>        //a segunda opção será fone" + Chr(13) + Chr(10) + _
          "</combo>" + Chr(13) + Chr(10) + _
          "<setfocus>1</setfocus>        //ativa o combo"

'LB_combo.ToolTipText = Texto
'LB_combo.ShowWhatsThis

End Sub

Private Sub LB_edicao_Click(Index As Integer)

'Dim Texto As String

'Texto = "Ex: Exibe todos caracteres digitados, permite a entrada de todos os tipos de dados, sem tamanho limite de dados," + Chr(13) + Chr(10) + _
         "a partir da linha 1 e coluna 1, sem mascara." + Chr(13) + Chr(10) + _
          "<edicao>" + Chr(13) + Chr(10) + _
          "  <eco>*</eco>                //exibe ' * ' no display quando digita algo" + Chr(13) + Chr(10) + _
          "  <enter></enter>             //sai ao apertar enter" + Chr(13) + Chr(10) + _
          "  <tipo>1</tipo>              //aparece somente" + Chr(13) + Chr(10) + _
          "  <tamanho>10</tamanho>       //o tamanho do campo de digitação será 10" + Chr(13) + Chr(10) + _
          "</edicao>"

'LB_edicao(1).ToolTipText = Texto
'LB_edicao(1).ShowWhatsThis

End Sub

Private Sub LB_encerrar_Click()

'Dim Texto As String

'Texto = "Ex: Reiniciar seu computador." + Chr(13) + Chr(10) + _
         "<encerrar>2</encerrar>"

'LB_encerrar.ToolTipText = Texto
'LB_encerrar.ShowWhatsThis

End Sub

Private Sub LB_getdadocampo_Click()

'Dim Texto As String

'Texto = "Ex: Numero do campo a ser lido." + Chr(13) + Chr(10) + _
         "<getdadocampo>1</getdadocampo> => onde sera lido o valor do campo 1"

'LB_getdadocampo.ToolTipText = Texto
'LB_getdadocampo.ShowWhatsThis

End Sub

Private Sub LB_getdadocombo_Click()

'Dim Texto As String

'Texto = "Ex: Numero do combo a ser lido." + Chr(13) + Chr(10) + _
         "<getdadocombo>1</getdadocombo> => onde sera lido o valor do combo 1"

'LB_getdadocombo.ToolTipText = Texto
'LB_getdadocombo.ShowWhatsThis

End Sub

Private Sub LB_imprimir_Click()

'Dim Texto As String

'Texto = "Ex: Imprime o texto 'Daruma' no display na linha 2 e coluna 10." + Chr(13) + Chr(10) + _
          "<imprimir>" + Chr(13) + Chr(10) + _
            "  <texto>Daruma</texto>" + Chr(13) + Chr(10) + _
            "  <linha> 2 </linha>" + Chr(13) + Chr(10) + _
          "  <coluna> 10 </coluna>" + Chr(13) + Chr(10) + _
          "</imprimir>"

'LB_imprimir.ToolTipText = Texto
'LB_imprimir.ShowWhatsThis

End Sub

Private Sub LB_Limpar_Click(Index As Integer)

'Dim Texto As String

'Texto = "Ex: Limpa as duas linhas do display." + Chr(13) + Chr(10) + _
         "<limpar> 0 </limpar>"

'LB_Limpar(0).ToolTipText = Texto
'LB_Limpar(0).ShowWhatsThis

End Sub

Private Sub LB_menu_Click()

'Dim Texto As String

'Texto = "Ex: Cria um estilo de paginacao para seu menu." + Chr(13) + Chr(10) + _
         "<menu>" + Chr(13) + Chr(10) + _
         "  <estilo>1</estilo>         //2 opcoes por pagina" + Chr(13) + Chr(10) + _
         "  <direcao>h</direcao>       //Paginacao horizontal" + Chr(13) + Chr(10) + _
         "  <hint>cabecalho</hint>   //Este cabecalho fica na 1ª linha do display e as opcoes na 2ª. Funciona apenas com o estilo 1" + Chr(13) + Chr(10) + _
         "  <opcao1>Tela1</opcao1>" + Chr(13) + Chr(10) + _
         "  <opcao2>Tela2</opcao2>" + Chr(13) + Chr(10) + _
         "  <opcao3>Tela3</opcao3>" + Chr(13) + Chr(10) + _
         "</menu>"

'LB_menu.ToolTipText = Texto
'LB_menu.ShowWhatsThis

End Sub

Private Sub LB_modocursor_Click()

'Dim Texto As String

'Texto = "Ex: Com cursor simples." + Chr(13) + Chr(10) + _
         "<modocursor> 1 </modocursor>"

'LB_modocursor.ToolTipText = Texto
'LB_modocursor.ShowWhatsThis

End Sub

Private Sub LB_pos_Click()

'Dim Texto As String

'Texto = "Ex: Posicionar o cursor do display na linha 1 e coluna 1." + Chr(13) + Chr(10) + _
         "<pos>" + Chr(13) + Chr(10) + _
         "  <linha> 1 </linha>" + Chr(13) + Chr(10) + _
         "  <coluna> 1 </coluna>" + Chr(13) + Chr(10) + _
         "</pos>"

'LB_pos.ToolTipText = Texto
'LB_pos.ShowWhatsThis

End Sub

Private Sub LB_setfocus_Click()

'Dim Texto As String

'Texto = "Ex: A tag setfocus recebe 1 parametro: Um número inteiro indicando qual dos campos ou combos comeca com foco." + Chr(13) + Chr(10) + _
         "<imprimir>" + Chr(13) + Chr(10) + _
         "  <texto>Nome:</texto>         //imprime o texto 'nome:'" + Chr(13) + Chr(10) + _
         "</imprimir>" + Chr(13) + Chr(10) + _
         "<campo>" + Chr(13) + Chr(10) + _
         "  <tipo>2</tipo>               //aceita apenas letras" + Chr(13) + Chr(10) + _
         "  <tamanho>15</tamanho>        //o tamanho do campo sera 15" + Chr(13) + Chr(10) + _
         "</campo>" + Chr(13) + Chr(10) + _
         "<imprimir>" + Chr(13) + Chr(10) + _
         "  <texto>Fone:</texto>         //imprime o texto 'Fone:'" + Chr(13) + Chr(10) + _
         "  <linha>2</linha>             //na 2º linha" + Chr(13) + Chr(10) + _
         "</imprimir>" + Chr(13) + Chr(10) + _
         "<campo>" + Chr(13) + Chr(10) + _
         "  <tipo>1</tipo>               //aceita apenas numeros" + Chr(13) + Chr(10) + _
         "  <tamanho>8</tamanho>     //o tamanho do campo sera 8" + Chr(13) + Chr(10) + _
         "</campo>" + Chr(13) + Chr(10) + _
         "<combo>" + Chr(13) + Chr(10) + _
         "  <linha>1</linha>             //linha 1" + Chr(13) + Chr(10) + _
         "  <coluna>15</coluna>          //coluna 15" + Chr(13) + Chr(10) + _
         "  <tamanho>10</tamanho>        //o tamanho do combo será 10" + Chr(13) + Chr(10) + _
         "  <opcao1>nome</opcao1>        //a primeira opção será nome" + Chr(13) + Chr(10) + _
         "  <opcao2>fone</opcao2>        //a segunda opção será fone" + Chr(13) + Chr(10) + _
         "</combo>" + Chr(13) + Chr(10) + _
         "<setfocus>2</setfocus>          //ativa os campos com foco inicialmente no 2"


'LB_setfocus.ToolTipText = Texto
'LB_setfocus.ShowWhatsThis

End Sub

Private Sub MN_AtivarAuditoria_Click()

Dim iRetorno As Integer

  MN_DesativarAuditoria.Checked = False
  MN_AtivarAuditoria.Checked = False
  iRetorno = regAuditoria_TA2000_Daruma("1")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_AtivarAuditoria.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_Combo_Click()

TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<limpar>0</limpar><combo><linha>1</linha><coluna>15</coluna><tamanho>10</tamanho><opcao1>nome</opcao1><opcao2>fone</opcao2></combo><setfocus>1</setfocus><campo><tipo>2</tipo><tamanho>15</tamanho></campo><setfocus>2</setfocus>"


End Sub

Private Sub MN_CriarMenu_Click()

TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<limpar>0</limpar><menu><estilo>2</estilo><direcao>V</direcao><opcao1>Cadastrar Item</opcao1><opcao2>Consultar Cadastro</opcao2><opcao3>Alterar Cadastro</opcao3><opcao4>Eliminar Cadastro</opcao4></menu>"


End Sub

Private Sub MN_DesativarAuditoria_Click()

Dim iRetorno As Integer

  MN_DesativarAuditoria.Checked = False
  MN_AtivarAuditoria.Checked = False
  iRetorno = regAuditoria_TA2000_Daruma("0")
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      MN_DesativarAuditoria.Checked = True
      Else
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_eDefinirProduto_Daruma_Click()

Dim iRetorno As Integer
Dim sProduto As String

sProduto = "TA2000"
  
  iRetorno = regCodePageAutomatico_DUAL_DarumaFramework("sProduto")
  
  If (iRetorno = 1) Then
      MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
  
      Else
      
      MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
      End If
      
End Sub

Private Sub MN_Edicao_Click()

TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<limpar>0</limpar><edicao><eco>0</eco><tipo>3</tipo><tamanho>10</tamanho><esc>-27</esc><linha>1</linha><coluna>1</coluna></edicao>"


End Sub

Private Sub MN_Encerrar_Click()

TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<encerrar>3</encerrar>"

End Sub

Private Sub MN_FecharTA2000_Click()

Unload Me 'Fechar Formulario

End Sub

Private Sub MN_GetDadoCampo_Click()

TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<limpar>0</limpar><imprimir><texto>Artigo:1234</texto><linha>1</linha><coluna>1</coluna></imprimir><imprimir><texto>Descr:Agua sem Gas</texto><linha>1</linha><coluna>15</coluna></imprimir><imprimir><texto>Valor:1234</texto><linha>2</linha><coluna>1</coluna></imprimir><imprimir><texto>Qtda:</texto><linha>2</linha><coluna>12</coluna></imprimir><campo><valor>1</valor><tipo>3</tipo><tamanho>1</tamanho><linha>2</linha><coluna>17</coluna></campo><modocursor>2</modocursor><setfocus>1</setfocus><getdadocampo>1</getdadocampo>"

End Sub



Private Sub MN_ImprimirTexto_Click()


TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<limpar>0</limpar><imprimir><texto>Texto</texto><linha>2</linha><coluna>11</coluna></imprimir>"


End Sub

Private Sub MN_LimparDisplay_Click()


TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<limpar>0</limpar>"

End Sub

Private Sub MN_Mascaras_Click()

TB_Comando.Text = ""
TB_Resultado.Text = ""

TB_Comando.Text = "<limpar>0</limpar><edicao><mascara>R$#.###,## - Nome:!!!!!!!!!!!!!!!!!</mascara></edicao>"


End Sub

Private Sub MN_regMarcadorOpcao_TA2000_Daruma_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Digite a opcao para ser o Marcador do seu display:", "Daruma DLL Framework", "*")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regMarcadorOpcao_TA2000_Daruma(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar o marcador!", vbInformation, "Daruma DLL Framework"
      End If
      End If
      
End Sub

Private Sub MN_regMascara_TA2000_Darum_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
 
  boTexto = InputBox("Digite a Mascara a ser utilizada:", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regMascara_TA2000_Daruma(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a mascara!", vbInformation, "Daruma DLL Framework"
      End If
      End If

End Sub

Private Sub MN_regMascaraEco_TA2000_Daruma_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Digite o tipo da mascara eco a ser utilizada:", "Daruma DLL Framework", "0")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regMascaraEco_TA2000_Daruma(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar o tipo da mascara eco!", vbInformation, "Daruma DLL Framework"
      End If
      End If
      
End Sub

Private Sub MN_regMascaraLetra_TA2000_Daruma_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
 
  boTexto = InputBox("Digite o tipo da mascara letra a ser utilizada:", "Daruma DLL Framework", "!")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regMascaraLetra_TA2000_Daruma(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar o tipo da mascara letra!", vbInformation, "Daruma DLL Framework"
      End If
      End If
      
End Sub

Private Sub MN_regMascaraNumero_TA2000_Daruma_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer


  boTexto = InputBox("Digite o tipo da mascara numero a ser utilizada:", "Daruma DLL Framework", "#")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regMascaraNumero_TA2000_Daruma(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar o tipo da mascara numero!", vbInformation, "Daruma DLL Framework"
      End If
      End If

End Sub

Private Sub MN_regMensagemBoasVindasLinha1_TA2000_Daruma_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  

  boTexto = InputBox("Digita a mensagem de Boas-Vindas (1 Linha):", "Daruma DLL Framework", "*******BemVindo ao TA2000 Daruma******")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regMensagemBoasVindasLinha1_TA2000_Daruma(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a mensagem de Boas-Vindas (1 Linha).", vbInformation, "Daruma DLL Framework"
      End If
      End If

End Sub

Private Sub MN_regMensagemBoasVindasLinha2_TA2000_Daruma_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Digita a mensagem de Boas-Vindas (2 Linha):", "Daruma DLL Framework", "****www.desenvolvedoresdaruma.com.br****")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regMensagemBoasVindasLinha2_TA2000_Daruma(boTexto)
          If (iRetorno = 1) Then
          MsgBox "Configuração realizada com sucesso.", vbInformation, "Daruma DLL Framework"
        Else
          MsgBox "Erro ao Configurar a mensagem de Boas-Vindas (2 Linha).", vbInformation, "Daruma DLL Framework"
      End If
      End If
      
End Sub

Private Sub MN_regPorta_TA2000_Daruma_Click()

Dim boRetorno As Boolean
Dim boTexto As String
Dim iRetorno As Integer

  
  
  boTexto = InputBox("Digita a Porta de Comunicação:", "Daruma DLL Framework")
  boRetorno = True
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Erro ao incluir dados no Registro(Registry)!", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regPorta_TA2000_Daruma(boTexto)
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
