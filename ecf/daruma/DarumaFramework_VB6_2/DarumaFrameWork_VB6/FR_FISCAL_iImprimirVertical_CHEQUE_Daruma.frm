VERSION 5.00
Begin VB.Form FR_FISCAL_iImprimirVertical_CHEQUE_Daruma 
   Caption         =   "Método iImprimirVertical_CHEQUE_Daruma"
   ClientHeight    =   4740
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5370
   LinkTopic       =   "Form1"
   ScaleHeight     =   4740
   ScaleWidth      =   5370
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_NumeroBanco 
      Height          =   285
      Left            =   1680
      TabIndex        =   7
      Text            =   "001"
      Top             =   240
      Width           =   2895
   End
   Begin VB.TextBox TB_Cidade 
      Height          =   285
      Left            =   1680
      TabIndex        =   6
      Text            =   "Cidade"
      Top             =   840
      Width           =   2895
   End
   Begin VB.TextBox TB_Data 
      Height          =   285
      Left            =   1680
      TabIndex        =   5
      Text            =   "01012011"
      Top             =   1440
      Width           =   2895
   End
   Begin VB.TextBox TB_Nome 
      Height          =   285
      Left            =   1680
      TabIndex        =   4
      Text            =   "Favorecido"
      Top             =   2040
      Width           =   2895
   End
   Begin VB.TextBox TB_Texto 
      Height          =   285
      Left            =   1680
      TabIndex        =   3
      Text            =   "Texto Livre"
      Top             =   2640
      Width           =   2895
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   1680
      TabIndex        =   2
      Text            =   "1,00"
      Top             =   3240
      Width           =   2895
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   1920
      TabIndex        =   1
      Top             =   3960
      Width           =   1215
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   3360
      TabIndex        =   0
      Top             =   3960
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Numero do Banco:"
      Height          =   255
      Left            =   240
      TabIndex        =   13
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Cidade:"
      Height          =   255
      Left            =   1080
      TabIndex        =   12
      Top             =   840
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Data:"
      Height          =   255
      Left            =   1200
      TabIndex        =   11
      Top             =   1440
      Width           =   495
   End
   Begin VB.Label Label4 
      Caption         =   "Nome Favorecido:"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Label Label5 
      Caption         =   "Texto Livre:"
      Height          =   255
      Left            =   720
      TabIndex        =   9
      Top             =   2640
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   1200
      TabIndex        =   8
      Top             =   3240
      Width           =   495
   End
End
Attribute VB_Name = "FR_FISCAL_iImprimirVertical_CHEQUE_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim sNumeroBanco As String
sNumeroBanco = TB_NumeroBanco.Text
Dim sCidade As String
sCidade = TB_Cidade.Text
Dim sData As String
sData = TB_Data.Text
Dim sNomeFavorecido As String
sNomeFavorecido = TB_Nome.Text
Dim sTextoFrente As String
sTextoFrente = TB_Texto.Text
Dim sValorCheque As String
sValorCheque = TB_Valor.Text

iRetorno = iImprimirVertical_CHEQUE_Daruma(sNumeroBanco, sCidade, sData, sNomeFavorecido, sTextoFrente, sValorCheque)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

