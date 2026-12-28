VERSION 5.00
Begin VB.Form frmCidadeFavorecido 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inclusão da Cidade e do Favorecido no Arquivo Ini"
   ClientHeight    =   2190
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4980
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   4980
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   1395
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   4695
      Begin VB.TextBox txtFavorecido 
         Height          =   285
         Left            =   1200
         MaxLength       =   45
         TabIndex        =   1
         Top             =   840
         Width           =   3255
      End
      Begin VB.TextBox txtCidade 
         Height          =   285
         Left            =   1200
         MaxLength       =   27
         TabIndex        =   0
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label lblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "Favorecido:"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   840
         Width           =   840
      End
      Begin VB.Label lblIndice 
         AutoSize        =   -1  'True
         Caption         =   "Cidade:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   540
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2280
      TabIndex        =   2
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   1680
      Width           =   1215
   End
End
Attribute VB_Name = "frmCidadeFavorecido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_IncluiCidadeFavorecido(txtCidade, txtFavorecido)

    'Como essa função trabalha com o arquivo de inicialização
    'BemaFI32.ini e não manda comando nenhum para a impressora
    'NÃO se deve chamar a função para ler o retorno da impressora.
    'Se a função de leitura do retorno da impressora for chamada
    'será retornado o status referente ao último comando enviado
    'à impressoara
    
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmCidadeFavorecido)
End Sub


Private Sub txtCidade_GotFocus()
    Call DestacaTexto(txtCidade)
End Sub


Private Sub txtFavorecido_GotFocus()
    Call DestacaTexto(txtFavorecido)
End Sub
