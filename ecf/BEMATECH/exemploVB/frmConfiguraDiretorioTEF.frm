VERSION 5.00
Begin VB.Form frmConfiguraDiretorioTEF 
   Caption         =   "Configuração do Diretório para os Arquivos TEF"
   ClientHeight    =   2340
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6465
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2340
   ScaleWidth      =   6465
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   5160
      TabIndex        =   4
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5160
      TabIndex        =   5
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   4815
      Begin VB.TextBox Text2 
         Height          =   315
         Left            =   120
         TabIndex        =   3
         Text            =   "C:\TEF_DIAL\RESP"
         Top             =   1560
         Width           =   4575
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   120
         MaxLength       =   80
         TabIndex        =   1
         Text            =   "C:\TEF_DIAL\REQ"
         Top             =   600
         Width           =   4575
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Diretório dos Arquivos de Resposta:"
         Height          =   195
         Left            =   135
         TabIndex        =   2
         Top             =   1305
         Width           =   2535
      End
      Begin VB.Label lblTexto 
         AutoSize        =   -1  'True
         Caption         =   "Diretório dos Arquivos de Requisição:"
         Height          =   195
         Left            =   135
         TabIndex        =   0
         Top             =   330
         Width           =   2655
      End
   End
End
Attribute VB_Name = "frmConfiguraDiretorioTEF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmConfiguraDiretorioTEF)
End Sub

Private Sub Text1_GotFocus()
    Call DestacaTexto(Text1)
End Sub

Private Sub Text2_GotFocus()
    Call DestacaTexto(Text2)
End Sub

