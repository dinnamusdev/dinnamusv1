VERSION 5.00
Begin VB.Form FR_FISCAL_confCorrigirGeometria_CHEQUE_Daruma 
   Caption         =   "Método confCorrigirGeometria_CHEQUE_Daruma"
   ClientHeight    =   4620
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10380
   LinkTopic       =   "Form1"
   ScaleHeight     =   4620
   ScaleWidth      =   10380
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   9120
      TabIndex        =   33
      Top             =   4080
      Width           =   1095
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   7800
      TabIndex        =   32
      Top             =   4080
      Width           =   1095
   End
   Begin VB.TextBox TB_ColunaAutenticacao 
      Height          =   285
      Left            =   7800
      TabIndex        =   26
      Top             =   3480
      Width           =   2415
   End
   Begin VB.TextBox TB_LinhaAutenticaca 
      Height          =   285
      Left            =   7200
      TabIndex        =   25
      Top             =   3000
      Width           =   3015
   End
   Begin VB.TextBox TB_ColunaAno 
      Height          =   285
      Left            =   6720
      TabIndex        =   24
      Top             =   2520
      Width           =   3495
   End
   Begin VB.TextBox TB_ColunaMes 
      Height          =   285
      Left            =   6720
      TabIndex        =   23
      Top             =   2040
      Width           =   3495
   End
   Begin VB.TextBox TB_ColunaDia 
      Height          =   285
      Left            =   6720
      TabIndex        =   22
      Top             =   1560
      Width           =   3495
   End
   Begin VB.TextBox TB_ColunaCidade 
      Height          =   285
      Left            =   6840
      TabIndex        =   18
      Top             =   1080
      Width           =   3375
   End
   Begin VB.TextBox TB_DistCidade 
      Height          =   285
      Left            =   7080
      TabIndex        =   17
      Top             =   600
      Width           =   3135
   End
   Begin VB.TextBox TB_ColunaFavorecido 
      Height          =   285
      Left            =   7200
      TabIndex        =   16
      Top             =   120
      Width           =   3015
   End
   Begin VB.TextBox TB_DistFavorecido 
      Height          =   285
      Left            =   2400
      TabIndex        =   10
      Top             =   3480
      Width           =   2295
   End
   Begin VB.TextBox TB_ColunaSegExtenso 
      Height          =   285
      Left            =   2760
      TabIndex        =   9
      Top             =   3000
      Width           =   1935
   End
   Begin VB.TextBox TB_DistSegExtenso 
      Height          =   285
      Left            =   2880
      TabIndex        =   8
      Top             =   2520
      Width           =   1815
   End
   Begin VB.TextBox TB_ColunaPrimExtenso 
      Height          =   285
      Left            =   2640
      TabIndex        =   7
      Top             =   2040
      Width           =   2055
   End
   Begin VB.TextBox TB_DistPrimExtenso 
      Height          =   285
      Left            =   2760
      TabIndex        =   6
      Top             =   1560
      Width           =   1935
   End
   Begin VB.TextBox TB_ColunaValorNumerico 
      Height          =   285
      Left            =   2400
      TabIndex        =   2
      Top             =   1080
      Width           =   2295
   End
   Begin VB.TextBox TB_DistValorNumerico 
      Height          =   285
      Left            =   2640
      TabIndex        =   1
      Top             =   600
      Width           =   2055
   End
   Begin VB.TextBox TB_Banco 
      Height          =   285
      Left            =   1320
      TabIndex        =   0
      Top             =   120
      Width           =   3375
   End
   Begin VB.Label Label16 
      Caption         =   "Coluna (inicial) da autenticação frontal:"
      Height          =   255
      Left            =   5040
      TabIndex        =   31
      Top             =   3480
      Width           =   3015
   End
   Begin VB.Label Label15 
      Caption         =   "Linha da autenticação frontal:"
      Height          =   255
      Left            =   5040
      TabIndex        =   30
      Top             =   3000
      Width           =   3015
   End
   Begin VB.Label Label14 
      Caption         =   "Coluna (inicial) do ano:"
      Height          =   255
      Left            =   5040
      TabIndex        =   29
      Top             =   2520
      Width           =   3015
   End
   Begin VB.Label Label13 
      Caption         =   "Coluna (inicial) do mês:"
      Height          =   255
      Left            =   5040
      TabIndex        =   28
      Top             =   2040
      Width           =   3015
   End
   Begin VB.Label Label12 
      Caption         =   "Coluna (inicial) do dia:"
      Height          =   255
      Left            =   5040
      TabIndex        =   27
      Top             =   1560
      Width           =   3015
   End
   Begin VB.Label Label11 
      Caption         =   "Coluna (final) da cidade:"
      Height          =   255
      Left            =   5040
      TabIndex        =   21
      Top             =   1080
      Width           =   2415
   End
   Begin VB.Label Label10 
      Caption         =   "Distância à linha da cidade:"
      Height          =   255
      Left            =   5040
      TabIndex        =   20
      Top             =   600
      Width           =   2655
   End
   Begin VB.Label Label9 
      Caption         =   "Coluna (inicial) do favorecido:"
      Height          =   255
      Left            =   5040
      TabIndex        =   19
      Top             =   120
      Width           =   2535
   End
   Begin VB.Label Label8 
      Caption         =   "Distância à linha do favorecido:"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   3480
      Width           =   3015
   End
   Begin VB.Label Label7 
      Caption         =   "Coluna (inicial) do segundo extenso:"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   3000
      Width           =   3015
   End
   Begin VB.Label Label6 
      Caption         =   "Distância à linha do segundo extenso:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   2520
      Width           =   3015
   End
   Begin VB.Label Label5 
      Caption         =   "Coluna (inicial) do primeiro extenso:"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   2040
      Width           =   3015
   End
   Begin VB.Label Label4 
      Caption         =   "Distância à linha do primeiro extenso:"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   1560
      Width           =   3015
   End
   Begin VB.Label Label3 
      Caption         =   "Coluna (final) do valor numérico:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   2415
   End
   Begin VB.Label Label2 
      Caption         =   "Distância à linha do valor numérico:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Width           =   2655
   End
   Begin VB.Label Label1 
      Caption         =   "Número Banco:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "FR_FISCAL_confCorrigirGeometria_CHEQUE_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim sNumeroBanco As String
sNumeroBanco = TB_Banco.Text
Dim sDistValorNumerico As String
sDistValorNumerico = TB_DistValorNumerico.Text
Dim sColunaValorNumerico As String
sColunaValorNumerico = TB_ColunaValorNumerico.Text
Dim sDistPrimExtenso As String
sDistPrimExtenso = TB_DistPrimExtenso.Text
Dim sColunaPrimExtenso As String
sColunaPrimExtenso = TB_ColunaPrimExtenso.Text
Dim sDistSegExtenso As String
sDistSegExtenso = TB_DistSegExtenso.Text
Dim sColunaSegExtenso As String
sColunaSegExtenso = TB_ColunaSegExtenso.Text
Dim sDistFavorecido As String
sDistFavorecido = TB_DistFavorecido.Text
Dim sColunaFavorecido As String
sColunaFavorecido = TB_ColunaFavorecido.Text
Dim sDistCidade As String
sDistCidade = TB_DistCidade.Text
Dim sColunaCidade As String
sColunaCidade = TB_ColunaCidade.Text
Dim sColunaDia As String
sColunaDia = TB_ColunaDia.Text
Dim sColunaMes As String
sColunaMes = TB_ColunaMes.Text
Dim sColunaAno As String
sColunaAno = TB_ColunaAno.Text
Dim sLinhaAutenticacao As String
sLinhaAutenticacao = TB_LinhaAutenticaca.Text
Dim sColunaAutenticacao As String
sColunaAutenticacao = TB_ColunaAutenticacao.Text

iRetorno = confCorrigirGeometria_CHEQUE_Daruma(sNumeroBanco, sDistValorNumerico, sColunaValorNumerico, sDistPrimExtenso, sColunaPrimExtenso, sDistSegExtenso, sColunaSegExtenso, sDistFavorecido, sColunaFavorecido, sDistCidade, sColunaCidade, sColunaDia, sColunaMes, sColunaAno, sLinhaAutenticacao, sColunaAutenticacao)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub
