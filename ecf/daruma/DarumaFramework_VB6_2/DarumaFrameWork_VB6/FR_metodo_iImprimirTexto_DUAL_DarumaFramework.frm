VERSION 5.00
Begin VB.Form FR_DUAL_iImprimirTexto_DUAL_DarumaFramework 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método iImprimirTexto_DUAL_DarumaFramework                                         Daruma DDC"
   ClientHeight    =   8970
   ClientLeft      =   5670
   ClientTop       =   1140
   ClientWidth     =   8820
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   8820
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FR_TAGS 
      Caption         =   "TAGS:"
      Height          =   8775
      Left            =   4680
      TabIndex        =   6
      Top             =   120
      Width           =   4095
      Begin VB.Label LB_s2of5 
         AutoSize        =   -1  'True
         Caption         =   "<s2of5>12345678</s2of5>"
         Height          =   195
         Left            =   120
         TabIndex        =   42
         Top             =   7890
         Width           =   1935
      End
      Begin VB.Label LB_i2of5 
         AutoSize        =   -1  'True
         Caption         =   "<i2of5>1234</i2of5>"
         Height          =   195
         Left            =   120
         TabIndex        =   41
         Top             =   7680
         Width           =   1485
      End
      Begin VB.Label LB_Code128 
         AutoSize        =   -1  'True
         Caption         =   "<code128>123456789123-A-B-*_%-&</code128>"
         Height          =   195
         Left            =   120
         TabIndex        =   40
         Top             =   7440
         Width           =   3435
      End
      Begin VB.Label LB_gui 
         AutoSize        =   -1  'True
         Caption         =   "Acionar guilhotina <gui></gui>"
         Height          =   195
         Left            =   120
         TabIndex        =   39
         Top             =   8520
         Width           =   2160
      End
      Begin VB.Label LB_bmp 
         AutoSize        =   -1  'True
         Caption         =   "Carregar logotipo <bmp></bmp>"
         Height          =   195
         Left            =   120
         TabIndex        =   38
         Top             =   8310
         Width           =   2280
      End
      Begin VB.Label LB_Comandos 
         AutoSize        =   -1  'True
         Caption         =   "Comandos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   37
         Top             =   8085
         Width           =   945
      End
      Begin VB.Label LB_pdf 
         AutoSize        =   -1  'True
         Caption         =   "<pdf>1234</pdf>"
         Height          =   195
         Left            =   120
         TabIndex        =   36
         Top             =   7200
         Width           =   1245
      End
      Begin VB.Label LB_code11 
         AutoSize        =   -1  'True
         Caption         =   "<code11>12345678901</code11>"
         Height          =   195
         Left            =   125
         TabIndex        =   35
         Top             =   6960
         Width           =   2505
      End
      Begin VB.Label LB_msi 
         AutoSize        =   -1  'True
         Caption         =   "<msi>123456789</msi>"
         Height          =   195
         Left            =   120
         TabIndex        =   34
         Top             =   6720
         Width           =   1695
      End
      Begin VB.Label LB_codabar 
         AutoSize        =   -1  'True
         Caption         =   "<codabar>CODABAR</codabar>"
         Height          =   195
         Left            =   125
         TabIndex        =   33
         Top             =   6480
         Width           =   2385
      End
      Begin VB.Label LB_code93 
         AutoSize        =   -1  'True
         Caption         =   "<code93>CODE 93</code93>"
         Height          =   195
         Left            =   120
         TabIndex        =   32
         Top             =   6240
         Width           =   2190
      End
      Begin VB.Label LB_code39 
         AutoSize        =   -1  'True
         Caption         =   "<code39>CODE 39</code39>"
         Height          =   195
         Left            =   125
         TabIndex        =   31
         Top             =   6015
         Width           =   2190
      End
      Begin VB.Label LB_upc 
         AutoSize        =   -1  'True
         Caption         =   "<upc-a>12345678901</upc-a>"
         Height          =   195
         Left            =   125
         TabIndex        =   30
         Top             =   5800
         Width           =   2235
      End
      Begin VB.Label LB_ean8 
         AutoSize        =   -1  'True
         Caption         =   "<ean8>1234567</ean8>"
         Height          =   195
         Left            =   120
         TabIndex        =   29
         Top             =   5595
         Width           =   1785
      End
      Begin VB.Label LB_ean13 
         AutoSize        =   -1  'True
         Caption         =   "<ean13>123456789012</ean13>"
         Height          =   195
         Left            =   125
         TabIndex        =   28
         Top             =   5350
         Width           =   2415
      End
      Begin VB.Label LB_CdBarras 
         AutoSize        =   -1  'True
         Caption         =   "Imprimindo Codigos de Barras:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   27
         Top             =   5080
         Width           =   2580
      End
      Begin VB.Label LB_fe 
         AutoSize        =   -1  'True
         Caption         =   "Habilita o Modo Fonte Elite <fe>texto</fe>"
         Height          =   195
         Left            =   120
         TabIndex        =   26
         Top             =   4800
         Width           =   3000
      End
      Begin VB.Label LB_da 
         AutoSize        =   -1  'True
         Caption         =   "Duplica a Altura do caracter <da></da>"
         Height          =   195
         Left            =   125
         TabIndex        =   25
         Top             =   4560
         Width           =   2820
      End
      Begin VB.Label LB_ad 
         AutoSize        =   -1  'True
         Caption         =   "Alinhando a Direita <ad></ad>"
         Height          =   195
         Left            =   120
         TabIndex        =   24
         Top             =   4320
         Width           =   2175
      End
      Begin VB.Label LB_tb 
         AutoSize        =   -1  'True
         Caption         =   "Usando as Tabulacoes <tb></tb>"
         Height          =   195
         Left            =   125
         TabIndex        =   23
         Top             =   4080
         Width           =   2400
      End
      Begin VB.Label LB_a 
         AutoSize        =   -1  'True
         Caption         =   "Aguardar o Termino da Impressão: <a></a>"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   3840
         Width           =   3090
      End
      Begin VB.Label LB_g 
         AutoSize        =   -1  'True
         Caption         =   "Abrir Gaveta de Dinheiro: <g></g>"
         Height          =   195
         Left            =   125
         TabIndex        =   21
         Top             =   3600
         Width           =   2445
      End
      Begin VB.Label LB_sn 
         AutoSize        =   -1  'True
         Caption         =   "Sinal Sonoro, Apitar: <sn></sn>"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   3360
         Width           =   2250
      End
      Begin VB.Label LB_sp 
         Caption         =   "Inserir Espaços em Branco: <sp>NN</sp>"
         Height          =   255
         Left            =   125
         TabIndex        =   19
         Top             =   3120
         Width           =   3375
      End
      Begin VB.Label LB_hr 
         AutoSize        =   -1  'True
         Caption         =   "Imprimir Hora Atual: <hr></hr>"
         Height          =   195
         Left            =   125
         TabIndex        =   18
         Top             =   2880
         Width           =   2115
      End
      Begin VB.Label LB_dt 
         AutoSize        =   -1  'True
         Caption         =   "Imprimir Data Atual: <dt></dt>"
         Height          =   195
         Left            =   125
         TabIndex        =   17
         Top             =   2640
         Width           =   2115
      End
      Begin VB.Label LB_tc 
         AutoSize        =   -1  'True
         Caption         =   "Riscar Linha com Caracter Especifico: <tc>C</tc>"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   2400
         Width           =   3555
      End
      Begin VB.Label LB_sl 
         AutoSize        =   -1  'True
         Caption         =   "Saltar varias Linhas: <sl>NN</sl>Saltar varias Linhas"
         Height          =   195
         Left            =   125
         TabIndex        =   15
         Top             =   2160
         Width           =   3735
      End
      Begin VB.Label LB_l 
         Caption         =   "Saltar uma Linha: <l></l>Salto de uma Linha"
         Height          =   255
         Left            =   125
         TabIndex        =   14
         Top             =   1920
         Width           =   3255
      End
      Begin VB.Label LB_n 
         AutoSize        =   -1  'True
         Caption         =   "Texto Normal: <n>Normal</n>"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   1680
         Width           =   2145
      End
      Begin VB.Label LB_c 
         AutoSize        =   -1  'True
         Caption         =   "Texto Condensado: <c>Condensado</c>"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   1440
         Width           =   2955
      End
      Begin VB.Label LB_e 
         AutoSize        =   -1  'True
         Caption         =   "Texto Expandido: <e>Expandido</e>"
         Height          =   195
         Left            =   125
         TabIndex        =   11
         Top             =   1200
         Width           =   2655
      End
      Begin VB.Label LB_s 
         AutoSize        =   -1  'True
         Caption         =   "Texto em Sublinhado: <s>Sublinhado</s>"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   2970
      End
      Begin VB.Label LB_i 
         AutoSize        =   -1  'True
         Caption         =   "Texto em Italico: <i>Italico</i>"
         Height          =   195
         Left            =   125
         TabIndex        =   9
         Top             =   720
         Width           =   2130
      End
      Begin VB.Label LB_b 
         AutoSize        =   -1  'True
         Caption         =   "Texto em Negrito: <b>Negrito</b>"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   480
         Width           =   2430
      End
      Begin VB.Label LB_ce 
         AutoSize        =   -1  'True
         Caption         =   "Texto centralizado: <ce>Centralizado</ce>"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   3060
      End
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   5
      Top             =   8400
      Width           =   1815
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   8400
      Width           =   1815
   End
   Begin VB.CommandButton BT_CompletoSeparado 
      Caption         =   "Teste (Separado)"
      Height          =   375
      Left            =   2400
      TabIndex        =   3
      Top             =   7800
      Width           =   1815
   End
   Begin VB.CommandButton BT_Completo 
      Caption         =   "Teste (Completo)"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   7800
      Width           =   1815
   End
   Begin VB.Frame FR_TextoImprimir 
      Caption         =   "Digite o texto:"
      Height          =   7455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin VB.TextBox TB_Texto 
         Height          =   6855
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   1
         Top             =   360
         Width           =   4215
      End
   End
End
Attribute VB_Name = "FR_DUAL_iImprimirTexto_DUAL_DarumaFramework"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Completo_Click()

Dim iRetorno As Integer


  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><e><b>BUFFER COMPLETO</e></b>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<e>>DATA:<<dt>><</dt>><</e>><<l>><<l/>><<e>>Hora:<<hr>><</hr>><</e>><<l>><<l/>><<ce>>" + _
                  "Anvançando 5 Linhas<</ce>><<sl>>5<</sl>>Inserindo<<sp>>10<</sp>>10 espaços em Branco<<l>>" + _
                  "<<ce>>Formatação Normal<</ce>><<n>>DARUMA AUTOMAÇÃO!!<</n>><<l>><<ce>>NEGR+ITAL+SUBL+EXPAND<</ce>>" + _
                  "<<b>><<i>><<s>><<e>>DARUMA AUTOMAÇÃO!!<</b>><</i>><</s>><</e>><<l>><<ce>>NEGR+ITAL+SUBL+CONDENSADO<</ce>>" + _
                  "<<b>><<i>><<s>><<c>>DARUMA AUTOMAÇÃO!!<</b>><</i>><</s>><</c>><<l>><<ce>>NEGR+ITAL+SUBL+NORMAL<</ce>><<b>>" + _
                  "<<i>><<s>><<n>>DARUMA AUTOMAÇÃO!!<</b>><</i>><</s>><</n>><<l>><<ce>>EXPANDIDO<</ce>><<e>>DARUMA AUTOMAÇÃO!!" + _
                  "<<e>><<l>><<ce>>CONDENSADO<</ce>><<c>>DARUMA AUTOMAÇÃO!!<</c>><<l>><<ce>>NEGRITO+EXPANDIDO<</ce>><<b>><<e>>DARUMA AUTOMAÇÃO!!" + _
                  "<</b>><</e>><<l>><<ce>>Itálico+EXPANDIDO<</ce>><<i>><<e>>DARUMA AUTOMAÇÃO!!<</i>><</e>><<l>><<ce>>SUBLINHADO+EXPANDIDO<</ce>>" + _
                  "<<s>><<e>>DARUMA AUTOMAÇÃO!!<</s>><</e>><<l>><<ce>>NEGRITO+CONDENSADO<</ce>><<b>><<c>>DARUMA AUTOMAÇÃO!!<</b>><</c>><<l>>" + _
                  "<<ce>>Itálico+CONDENSADO<</ce>><<i>><<c>>DARUMA AUTOMAÇÃO!!<</i>><</c>><<l>><<ce>>SUBLINHADO+CONDENSADO<</ce>><<s>><<c>>" + _
                  "DARUMA AUTOMAÇÃO!!<</s>><</c>><<l>><<ce>>NEGRITO+NORMAL<</ce>><<b>><<n>>DARUMA AUTOMAÇÃO!!<</b>><</n>><<l>><<ce>>Itálico+NORMAL" + _
                  "<</ce>><<l>><<i>><<n>>DARUMA AUTOMAÇÃO!!<</i>><</n>><<l>><<ce>>SUBLINHADO+NORMAL<</ce>><<s>><<n>>DARUMA AUTOMAÇÃO!!<</s>><</n>>" + _
                  "<l>><<ce>>ALINHADO A DIREITA<</ce>><<ad>>DARUMA AUTOMAÇÃO!!<</ad>><<l>><<ce>>ALINHADO A DIREITA + EXPANDIDO<</ce>>" + _
                  "<<e>><<ad>>DARUMA AUTOMAÇÃO!!<</ad>><</e>><<l>><<ce>>ALINHADO A DIREITA + SUBLINHADO<</ce>><<ad>><<s>>DARUMA AUTOMAÇÃO!!<</s>><</ad>>" + _
                  "<<l>><<ce>>CENTRALIZADO + EXPANDIDO<</ce>><<e>><<ce>>DARUMA AUTOMAÇÃO!!<</ce>><</e>><<l>><<ce>>TABULADO NA COLUNA 10<</ce>> <<tb>><</tb>>" + _
                  " <<tb>><</tb>>DARUMA<<l>><<ce>>TABULADO NA COLUNA 30<</ce>> <<tb>><</tb>> <<tb>><</tb>> <<tb>><</tb>> <<tb>><</tb>> <<tb>><</tb>>DARUMA<<sl>>10<</sl>>" + _
        "<l></l><e>DATA:<dt></dt></e><l></l><e>Hora:<hr></hr></e><l></l><ce>Anvançando 5 Linhas</ce><sl>5</sl>" + _
        "Inserindo<sp>10</sp>10 espaços em Branco<l><ce>Formatação Normal</ce><n>DARUMA AUTOMAÇÃO!!</n><l><ce>NEGR+ITAL+SUBL+EXPAND</ce><b><i><s><e>DARUMA AUTOMAÇÃO!!</b></i></s></e><l>" + _
        "<n><ce>NEGR+ITAL+SUBL+CONDENSADO</ce></n><b><i><s><c>DARUMA AUTOMAÇÃO!!</b></i></s></c><l><ce>NEGR+ITAL+SUBL+NORMAL</ce><b><i><s><n>DARUMA AUTOMAÇÃO!!</b></i></s></n><l>" + _
        "<ce>EXPANDIDO</ce><e>DARUMA AUTOMAÇÃO!!</e><l><ce>CONDENSADO</ce><c>DARUMA AUTOMAÇÃO!!</c><l><ce>NEGRITO+EXPANDIDO</ce><b><e>DARUMA AUTOMAÇÃO!!</b></e><l>" + _
        "<ce>Itálico+EXPANDIDO</ce><i><e>DARUMA AUTOMAÇÃO!!</i></e><l><ce>SUBLINHADO+EXPANDIDO</ce><s><e>DARUMA AUTOMAÇÃO!!</s></e><l><ce>NEGRITO+CONDENSADO</ce><b><c>DARUMA AUTOMAÇÃO!!</b></c><l>" + _
        "<ce>Itálico+CONDENSADO</ce><i><c>DARUMA AUTOMAÇÃO!!</i></c><l><ce>SUBLINHADO+CONDENSADO</ce><s><c>DARUMA AUTOMAÇÃO!!</s></c><l><ce>NEGRITO+NORMAL</ce><b><n>DARUMA AUTOMAÇÃO!!</b></n><l>" + _
        "<ce>Itálico+NORMAL</ce><l><i><n>DARUMA AUTOMAÇÃO!!</i></n><l><ce>SUBLINHADO+NORMAL</ce><s><n>DARUMA AUTOMAÇÃO!!</s></n><l><ce>ALINHADO A DIREITA</ce><ad>DARUMA AUTOMAÇÃO!!</ad><l>" + _
        "<ce>ALINHADO A DIREITA + EXPANDIDO</ce><e><ad>DARUMA AUTOMAÇÃO!!</ad></e><l><ce>ALINHADO A DIREITA + SUBLINHADO</ce><ad><s>DARUMA AUTOMAÇÃO!!</s></ad><l>" + _
        "<ce>CENTRALIZADO + EXPANDIDO</ce><e><ce>DARUMA AUTOMAÇÃO!!</ce></e><l><ce>TABULADO NA COLUNA 10</ce> <tb></tb> <tb></tb>DARUMA<l>", 0)
        iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>TABULADO NA COLUNA 30</ce> <tb></tb> <tb></tb><tb></tb> <tb></tb> <tb></tb>DARUMA<sl>10</sl>", 0)
        iRetorno = iImprimirTexto_DUAL_DarumaFramework("<fe>Ativa o Modo fonte Elite</fe>", 0)

        iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><e><b>FIM BUFFER COMPLETO</e></b>", 0)
        iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sl>03</sl>", 0)

        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro ao realizar a impressão do BUFFER!", vbInformation, "Daruma DLL Framework"
            End If


End Sub

Private Sub BT_CompletoSeparado_Click()

Dim iRetorno As Integer


  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sn><l><ce><s>Teste com Formatação DHTM</s></ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<n>Estes são os carácteres que você poderá utilizar<n><l>Você poderá a qualquer monento combinar as formatações!!", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<b>><</b>> Para sinalizar Negrito", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<i>><</i>> Para sinalizar Itálico", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<s>><</s>> Para sinalizar Sublinhado", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<e>><</e>> Para sinalizar Expandido", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<c>><</c>> Para sinalizar Condensado", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<n>><</n>> Para sinalizar Normal", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<l>><</l>> Para Saltar Uma Linha", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<fe>><</fe>> Ativa o Modo fonte Elite", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<ad>><</ad>> Para alinhar a direita", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<ft>>n1,n2,...,n6<</ft>> Para habilitar tabulação", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<tb>><</tb>> Para saltar até a proxima tabulação", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<sl>>NN<</sl>> Para Saltar Várias Linhas", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<tc>>C<</tc>>Riscar Linha com Carácter Específico", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<ce>><</ce>> Para Centralizar", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<dt>><</dt>> Para Imprimir Data Atual", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<hr>><</hr>> Para Imprimir Hora Atual", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<sp>>NN<</sp>> Inserir NN Espaços em Branco", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<sn>><</sn>> Sinal Sonoro, Apitar", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<g>><</g>> Abre a Gaveta", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<<a>><</a>> Aguardar até o Término da Impressão", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><tc>_</tc><tc>_</tc>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e><ce>TABULAÇÃO</ce><e><tc>_</tc>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ft>05,10,15,20,30,40</ft>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>5</tb><tb>10</tb><tb>15</tb><tb>20</tb><tb>30</tb><tb>40</tb>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>5</tb><tb>10</tb><tb>15</tb><tb>20</tb><tb>30</tb><tb>40</tb>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>5</tb><tb>10</tb><tb>15</tb><tb>20</tb><tb>30</tb><tb>40</tb>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb>5</tb><tb>10</tb><tb>15</tb><tb>20</tb><tb>30</tb><tb>40</tb>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("Data<tb></tb>Veiculo<tb></tb>Cor<tb></tb>Placa<tb></tb>Hora", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<dt></dt><tb></tb>Golf<tb></tb><tb></tb>Branca<tb></tb>AJY5231<tb></tb>10:15", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<dt></dt><tb></tb>Focus<tb></tb>Vermelha<tb></tb>APG2013<tb></tb>13:45", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<dt></dt><tb></tb>Megane<tb></tb>Cinza<tb></tb>AAR5414<tb></tb>14:30", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<dt></dt><tb></tb>Corsa<tb></tb>Preto<tb></tb>AWK0189<tb></tb>20:40", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><tc>_</tc>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l></l><e>DATA:<dt></dt></e><l></l><e>Hora:<hr></hr></e><l></l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>Anvançando 3 Linhas</ce><sl>3</sl>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>Anvançando 1 Linha</ce><sl>1</sl>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l>Inserindo<sp>10</sp>10 espaços em Branco", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>Formatação Normal</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<n>DARUMA AUTOMAÇÃO!!</n><l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>NEGR+ITAL+SUBL+EXPAND</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b><i><s><e>DARUMA AUTOMAÇÃO!!</b></i></s></e>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>NEGR+ITAL+SUBL+CONDENSADO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b><i><s><c>DARUMA AUTOMAÇÃO!!</b></i></s></c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>NEGR+ITAL+SUBL+NORMAL</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b><i><s><n>DARUMA AUTOMAÇÃO!!</b></i></s></n>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>EXPANDIDO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e>DARUMA AUTOMAÇÃO!!<e>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>CONDENSADO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<c>DARUMA AUTOMAÇÃO!!</c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>NEGRITO+EXPANDIDO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b><e>DARUMA AUTOMAÇÃO!!</b></e>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>ITÁLICO+EXPANDIDO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<i><e>DARUMA AUTOMAÇÃO!!</i></e>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><dt></dt>SUBLINHADO+EXPANDIDO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<s><e>DARUMA AUTOMAÇÃO!!</s></e>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>NEGRITO+CONDENSADO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b><c>DARUMA AUTOMAÇÃO!!</b></c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>ITÁLICO+CONDENSADO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<i><c>DARUMA AUTOMAÇÃO!!</i></c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>SUBLINHADO+CONDENSADO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<s><c>DARUMA AUTOMAÇÃO!!</s></c>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>NEGRITO+NORMAL</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<b><n>DARUMA AUTOMAÇÃO!!</b></n>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>ITÁLICO+NORMAL</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><i><n>DARUMA AUTOMAÇÃO!!</i></n>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>SUBLINHADO+NORMAL</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<s><n>DARUMA AUTOMAÇÃO!!</s></n><l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>ALINHADO A DIREITA</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ad>DARUMA AUTOMAÇÃO!!</ad><l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>ALINHADO A DIREITA + EXPANDIDO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e><ad>DARUMA AUTOMAÇÃO!!</ad></e><l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>ALINHADO A DIREITA + SUBLINHADO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ad><s>DARUMA AUTOMAÇÃO!!</s></ad><l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>CENTRALIZADO + EXPANDIDO</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e><ce>DARUMA AUTOMAÇÃO!!</ce></e><l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ft>05,10,15,20,30,40</ft>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>TABULADO NA COLUNA 10</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb></tb><tb></tb>DARUMA<l>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce>TABULADO NA COLUNA 30</ce>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<tb></tb><tb></tb><tb></tb><tb></tb><tb></tb>DARUMA", 0)

  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<l><e><b>FIM TAGS COMPLETO</e></b>", 0)
  iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sl>03</sl>", 0)

        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro ao realizar a impressão das TAGS!", vbInformation, "Daruma DLL Framework"
            End If

End Sub

Private Sub BT_Enviar_Click()

  If (TB_Texto.Text = "") Then
    
      MsgBox "Digite um Texto", vbInformation, "Daruma DLL Framework"
    Else
      iRetorno = iImprimirTexto_DUAL_DarumaFramework(TB_Texto.Text, 0)
      If (iRetorno = 1) Then
        MsgBox "Impressão realizada com sucesso.", vbInformation, "Daruma DLL Framework"
      Else
        MsgBox "Erro ao Imprimir o texto, verifique a impressora", vbInformation, "Daruma DLL Framework"
        End If
    End If

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

