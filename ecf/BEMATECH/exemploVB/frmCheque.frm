VERSION 5.00
Begin VB.Form frmCheque 
   Caption         =   "Impressao de Cheques"
   ClientHeight    =   3840
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6870
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3840
   ScaleWidth      =   6870
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir Cheque"
      Default         =   -1  'True
      Height          =   375
      Left            =   3480
      TabIndex        =   9
      Top             =   3300
      Width           =   1575
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   5160
      TabIndex        =   10
      Top             =   3300
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados do Cheque:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3015
      Left            =   120
      TabIndex        =   11
      Top             =   120
      Width           =   6615
      Begin VB.OptionButton Option1 
         Caption         =   "Imprimir mensagem no verso do cheque"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   8
         Top             =   2640
         Value           =   -1  'True
         Width           =   3495
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Imprimir mensagem na frente do cheque"
         Height          =   255
         Index           =   0
         Left            =   2040
         TabIndex        =   7
         Top             =   2400
         Width           =   3495
      End
      Begin VB.TextBox txtAvancoLinhas 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   6
         Text            =   "0"
         Top             =   2400
         Width           =   495
      End
      Begin VB.TextBox txtData 
         Height          =   285
         Left            =   5040
         TabIndex        =   4
         Top             =   1440
         Width           =   1455
      End
      Begin VB.TextBox txtMensagem 
         Height          =   285
         Left            =   1080
         MaxLength       =   120
         TabIndex        =   5
         Text            =   "Mensagem promocional"
         Top             =   1920
         Width           =   5415
      End
      Begin VB.TextBox txtCidade 
         Height          =   285
         Left            =   1080
         MaxLength       =   27
         TabIndex        =   3
         Text            =   "Curitiba"
         Top             =   1440
         Width           =   3135
      End
      Begin VB.TextBox txtValor 
         Height          =   285
         Left            =   5040
         TabIndex        =   1
         Text            =   "150,00"
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox txtFavorecido 
         Height          =   285
         Left            =   1080
         MaxLength       =   45
         TabIndex        =   2
         Text            =   "Bematech"
         Top             =   960
         Width           =   5415
      End
      Begin VB.TextBox txtBanco 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   0
         Text            =   "001"
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label7 
         Caption         =   "Avanço de Linhas:"
         Height          =   435
         Left            =   120
         TabIndex        =   18
         Top             =   2400
         Width           =   855
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mensagem:"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   1995
         Width           =   825
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Data:"
         Height          =   195
         Left            =   4440
         TabIndex        =   16
         Top             =   1530
         Width           =   390
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "&Valor:"
         Height          =   195
         Left            =   4470
         TabIndex        =   15
         Top             =   570
         Width           =   405
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Cidade:"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   1515
         Width           =   540
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Favorecido:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   1065
         Width           =   840
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Banco:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   525
         Width           =   510
      End
   End
End
Attribute VB_Name = "frmCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit





Private Sub txtAvancoLinhas_GotFocus()
    Call DestacaTexto(txtAvancoLinhas)
End Sub

Private Sub txtBanco_GotFocus()
    Call DestacaTexto(txtBanco)
End Sub


Private Sub txtCidade_GotFocus()
    Call DestacaTexto(txtCidade)
End Sub



Private Sub txtData_GotFocus()
    Call DestacaTexto(txtData)
End Sub

Private Sub txtFavorecido_GotFocus()
    Call DestacaTexto(txtFavorecido)
End Sub



Private Sub txtMensagem_GotFocus()
    Call DestacaTexto(txtMensagem)
End Sub

Private Sub txtValor_Gotfocus()
    Call DestacaTexto(txtValor)
End Sub

Private Sub txtValor_LostFocus()
    txtValor.Text = Format(txtValor.Text, "##,##0.00")
End Sub

Private Sub cmdImprimir_Click()
    Dim Flag As String
    
    'Obs.: A Impressão de cheques só é possível na
    'impressora MP-40 ou MP6000
    
    If Me.Tag = "MFD" Then
        If Option1(0).Value = True Then
            Flag = "0" 'impressao da mensagem na frente do cheque
        Else
            Flag = "1" 'impressao da mensagem no verso do cheque
        End If
        
        Retorno = Bematech_FI_ImprimeChequeMFD(txtBanco, txtValor, _
                  txtFavorecido, txtCidade, txtData, txtMensagem, Flag, txtAvancoLinhas)
    Else
        Retorno = Bematech_FI_ImprimeCheque(txtBanco, txtValor, _
                  txtFavorecido, txtCidade, txtData, txtMensagem)
    End If
    
    Call VerificaRetornoImpressora("", "", "Impressão de Cheques")
    
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmCheque)
End Sub
