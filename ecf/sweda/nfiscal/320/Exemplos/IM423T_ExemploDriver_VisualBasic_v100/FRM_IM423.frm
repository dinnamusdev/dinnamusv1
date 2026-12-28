VERSION 5.00
Begin VB.Form FRM_IM423 
   Caption         =   "Diebold Procomp - Versão 1.00"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton BT_Imprimir 
      Caption         =   "Texto"
      Height          =   495
      Left            =   360
      TabIndex        =   0
      Top             =   1935
      Width           =   1335
   End
   Begin VB.CommandButton BT_Sair 
      Caption         =   "Sair"
      Height          =   495
      Left            =   3030
      TabIndex        =   2
      Top             =   1935
      Width           =   1335
   End
   Begin VB.CommandButton BT_Demonstração 
      Caption         =   "Demonstração"
      Height          =   495
      Left            =   1695
      TabIndex        =   1
      Top             =   1935
      Width           =   1335
   End
   Begin VB.Label Linha3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Impressora: IM423T"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   233
      TabIndex        =   5
      Top             =   870
      Width           =   4215
   End
   Begin VB.Label Linha1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Programa Demonstração do Driver"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   233
      TabIndex        =   4
      Top             =   120
      Width           =   4215
   End
   Begin VB.Label Linha2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Módulo: IT423T"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   233
      TabIndex        =   3
      Top             =   495
      Width           =   4215
   End
End
Attribute VB_Name = "FRM_IM423"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const NumeroColunas = 50

Const LinhaRodape1 = "Estrada da Aldeinha, 618 - Alphaville"
Const LinhaRodape2 = "Barueri - SP - Brasil  CEP: 06465-100"
Const LinhaRodape3 = "Fone (11) 4191-2581 - Fax (11) 4195-1532"
Const LinhaRodape4 = "email: suporte@mecaf.com.br"

Const Fonte_Normal = "Arial"
Private Function Centralizar(pString As String, iColunas As Integer) As String
    Dim iNumBytes As Integer
    Dim iDif As Integer
    Dim iAntes As Integer
    Dim iDepois As Integer
    If iColunas < 0 Then
        Return
    End If
    iNumBytes = Len(pString)
    If iNumBytes < 0 Or iNumBytes > iColunas Then
        Exit Function
    End If
    iDif = iColunas - iNumBytes
    iAntes = 0
    iDepois = 0
    If iDif > 1 Then
        iAntes = iDif / 2
        iDepois = iDif / 2
        If (iDif Mod 2) > 0 Then
            iDepois = iDepois - 1
        End If
    End If
    Centralizar = Space(iAntes) + pString + Space(iDepois)
End Function
Private Sub ImprimeCabecalho()
    Printer.FontBold = True
    Printer.FontName = Fonte_Normal
    Printer.Font.Size = 10
    Printer.Print Centralizar(Linha1.Caption, NumeroColunas) + Chr(10)
    Printer.Print Linha2.Caption
    Printer.Print Linha3.Caption
    Printer.Print "Driver atual: " + Printer.DeviceName
    Printer.Print Chr(10) + Chr(10)
    Printer.FontBold = False
End Sub
Private Sub ImprimeRodape()
    Printer.FontName = Fonte_Normal
    Printer.FontBold = True
    Printer.Font.Size = 10
    Printer.Print Chr(10) + Chr(10)
    Printer.Print Centralizar(FRM_IM423.Caption, NumeroColunas / 2)
    Printer.FontBold = False
    
    Printer.FontName = Fonte_Normal
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print LinhaRodape1
    Printer.Print LinhaRodape2
    Printer.Print LinhaRodape3
    Printer.Print LinhaRodape4
End Sub

Private Sub BT_Imprimir_Click()

    Call ImprimeCabecalho
    
    Printer.FontName = Fonte_Normal
    Printer.Font.Size = 12
    
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "A  Mecaf Eletrônica S.A  desde  sua"
    Printer.Print "constituição em 1994, vem especiali-"
    Printer.Print "zando-se em desenvolver,  projetar e"
    Printer.Print "fabricar produtos  para  os mercados"
    Printer.Print "de  automação  bancária, automação"
    Printer.Print "comercial e também projetos especiais"
    Printer.Print "sob medida para os clientes, utilizando"
    Printer.Print "alta inovação tecnológica." + Chr(10) + Chr(10)
   
    
    Printer.FontBold = True
    Printer.Print "Segmentos de Atuação" + Chr(10)
    Printer.FontBold = False
    
    Printer.FontUnderline = True
    Printer.Print "Automação bancária" + Chr(10)
    Printer.FontUnderline = False
    
    
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "A empresa é líder  no  fornecimento de"
    Printer.Print "impressoras autenticadoras e módulos"
    Printer.Print "de impressão, para terminais financei-"
    Printer.Print "ros e de auto-atendimento em automa-"
    Printer.Print "ção bancária. A comercialização neste"
    Printer.Print "segmento é  sempre  realizada através"
    Printer.Print "de seus clientes integradores de solu-"
    Printer.Print "ção, que utilizam os produtos fabrica-"
    Printer.Print "dos pela Mecaf em suas soluções em"
    Printer.Print "regime de  OEM. Nossas  impressoras"
    Printer.Print "autenticadoras e leitores de documen-"
    Printer.Print "tos para  terminais  financeiros, além"
    Printer.Print "dos módulos impressores que incorpo-"
    Printer.Print "ram  os  equipamentos de auto-atendi-"
    Printer.Print "mento, estão presentes nos principais"
    Printer.Print "Bancos do país." + Chr(10) + Chr(10)
    
    Printer.FontUnderline = True
    Printer.Print "Automação comercial" + Chr(10)
    Printer.FontUnderline = False
    
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "A Mecaf realiza a comercialização de"
    Printer.Print "produtos neste importante segmento,"
    Printer.Print "através de distribuidores autorizados e"
    Printer.Print "integradores em regime de OEM, para"
    Printer.Print "os quais está sempre desenvolvendo"
    Printer.Print "produtos de alta confiabilidade." + Chr(10) + Chr(10)
    
    Printer.FontUnderline = True
    Printer.Print "Projetos especiais" + Chr(10)
    Printer.FontUnderline = False
    
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "Em função de parcerias com empresas"
    Printer.Print "nacionais e internacionais a Mecaf de-"
    Printer.Print "senvolveu  capacidade  de  reunir  as"
    Printer.Print "mais modernas tecnologias, a favor do"
    Printer.Print "desenvolvimento de produtos, para sa-"
    Printer.Print "tisfazer os mais exigentes requisitos de"
    Printer.Print "segurança, confiabilidade e facilidade"
    Printer.Print "na  operação  de  seus  produtos. A in-"
    Printer.Print "dustrialização dos Terminais de Aten-"
    Printer.Print "dimento do SUS e o projeto da impres-"
    Printer.Print "sora  térmica  para  Urna  Eletrônica,"
    Printer.Print "também fazem parte de um grande de-"
    Printer.Print "safio que foi bem sucedido em projetos"
    Printer.Print "personalizados."
    
    Call ImprimeRodape
    
    Printer.EndDoc
End Sub

Private Sub BT_Demonstração_Click()
    Dim Indx As Integer
    Dim PrinterMsg As String
    
    Call ImprimeCabecalho
    
    '
    ' Obtém e imprime os Fontes disponibilizados pelo Driver
    '
    For Indx = 0 To Printer.FontCount - 1
       Printer.Font = Fonte_Normal
       Printer.Print Str(Indx) + ". " + Printer.Fonts(Indx)
       Printer.Font = Printer.Fonts(Indx)
       Printer.Print " " + Printer.Fonts(Indx)
    Next
    Printer.Print Chr(10)
    
    
    '
    ' Teste de atributos Negrito, Itálico e Sublinhado
    '
    Printer.FontName = Fonte_Normal
    Printer.FontBold = True
    Printer.Print Chr(10)
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print Centralizar("Teste de atributos", NumeroColunas)
    Printer.Print Chr(10)
    Printer.FontBold = False
    
    '
    ' Testa o Fonte Interno Normal utilizando
    ' atributo Negrito
    '
    Printer.FontName = Fonte_Normal
    Printer.Print "Fonte Interno: " + Fonte_Normal + Chr(10)
    
    Printer.FontBold = False
    Printer.FontItalic = False
    Printer.FontUnderline = False
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print Fonte_Normal + " sem atributos"
    
    Printer.FontBold = True
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print Fonte_Normal + " com Negrito"
    Printer.FontBold = False
    
    
    '
    ' Testa o Fonte True Type Arial 10 utilizando
    ' atributos Negrito e Itálico
    '
    Printer.FontName = Fonte_Normal
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print Chr(10)
    Printer.Print "Fonte Externo: ARIAL 10" + Chr(10)
    
    Printer.FontName = "Arial"
    Printer.FontSize = 10
    
    Printer.FontBold = False
    Printer.FontItalic = False
    Printer.FontUnderline = False
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "ARIAL 10 sem atributos"
    
    
    Printer.FontBold = True
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "ARIAL 10 Negrito"
    Printer.FontBold = False
    
    Printer.FontItalic = True
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "ARIAL 10 Itálico"
    Printer.FontItalic = False
    
    Printer.FontBold = True
    Printer.FontItalic = True
    '-------------"1234567890123456789012345678901234567890"
    Printer.Print "ARIAL 10 Negrito+Itálico"
    
    
    Call ImprimeRodape
    
    Printer.EndDoc
End Sub

Private Sub BT_Sair_Click()
    Unload Me
End Sub

