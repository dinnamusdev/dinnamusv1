VERSION 5.00
Begin VB.Form frmLeituraValorFormaPagto 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1470
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1470
   ScaleWidth      =   4095
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   2295
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   120
         TabIndex        =   1
         Text            =   "Dinheiro"
         Top             =   600
         Width           =   2055
      End
      Begin VB.Label lblTexto 
         AutoSize        =   -1  'True
         Caption         =   "label"
         Height          =   195
         Left            =   120
         TabIndex        =   0
         Top             =   375
         Width           =   330
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmLeituraValorFormaPagto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ValorFormaPagto As String
    Dim Mensagem As String
  
    Screen.MousePointer = vbHourglass
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ValorFormaPagto = Space(1)
    Else
        ValorFormaPagto = Space(14)
    End If
    
    If frmLeituraValorFormaPagto.Caption = "Leitura do Valor da Forma de Pagamento" Then
        If Me.Tag = "VALOR FORMA MFD" Then
            Retorno = Bematech_FI_ValorFormaPagamentoMFD(Text1, ValorFormaPagto)
        Else
            Retorno = Bematech_FI_ValorFormaPagamento(Text1, ValorFormaPagto)
        End If
        
        Mensagem = "Valor da Forma de Pagamento '" & Text1 & "': "
    Else
        If Me.Tag = "VALOR TOT MFD" Then
            Retorno = Bematech_FI_ValorTotalizadorNaoFiscalmfd(Text1, ValorFormaPagto)
        Else
            Retorno = Bematech_FI_ValorTotalizadorNaoFiscal(Text1, ValorFormaPagto)
        End If
        
        Mensagem = "Valor do Totalizador '" & Text1 & "': "
    End If
    
    ValorFormaPagto = Mid(ValorFormaPagto, 1, 12) & "," & Mid(ValorFormaPagto, 13, 2)
    Call VerificaRetornoImpressora(Mensagem, ValorFormaPagto, "Informações da Impressora")
    
    Screen.MousePointer = vbNormal
    
End Sub

Private Sub Form_Load()
     Call CentralizaJanela(frmLeituraValorFormaPagto)
End Sub

Private Sub Text1_GotFocus()
    Call DestacaTexto(Text1)
End Sub
