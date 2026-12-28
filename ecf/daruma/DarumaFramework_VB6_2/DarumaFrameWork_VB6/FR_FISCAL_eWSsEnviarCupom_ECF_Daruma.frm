VERSION 5.00
Begin VB.Form FR_FISCAL_eWSsEnviarCupom_ECF_Daruma 
   Caption         =   "Método eWSsEnviarCupom_ECF_Daruma"
   ClientHeight    =   6960
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5715
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   5715
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   27
      Top             =   6360
      Width           =   975
   End
   Begin VB.CommandButton TB_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3480
      TabIndex        =   26
      Top             =   6360
      Width           =   975
   End
   Begin VB.TextBox Tb_Resposta 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2040
      TabIndex        =   25
      Top             =   5760
      Width           =   3495
   End
   Begin VB.TextBox TB_SyncAssync 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1680
      TabIndex        =   24
      Text            =   "0"
      Top             =   5280
      Width           =   1335
   End
   Begin VB.TextBox TB_NomeFantasia 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1320
      TabIndex        =   23
      Text            =   "UrmetDaruma"
      Top             =   960
      Width           =   4215
   End
   Begin VB.TextBox TB_IndiceSegment 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1440
      TabIndex        =   22
      Text            =   "7"
      Top             =   1440
      Width           =   4095
   End
   Begin VB.TextBox TB_CCF 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   600
      TabIndex        =   21
      Text            =   "999999"
      Top             =   1920
      Width           =   4935
   End
   Begin VB.TextBox TB_Data 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   600
      TabIndex        =   20
      Text            =   "30112012"
      Top             =   2400
      Width           =   4935
   End
   Begin VB.TextBox Tb_Hora 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   600
      TabIndex        =   19
      Text            =   "112200"
      Top             =   2880
      Width           =   4935
   End
   Begin VB.TextBox TB_Valor 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   600
      TabIndex        =   18
      Text            =   "0000000001000"
      Top             =   3360
      Width           =   4935
   End
   Begin VB.TextBox TB_ISS 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   480
      TabIndex        =   17
      Text            =   "0000000000000"
      Top             =   3840
      Width           =   5055
   End
   Begin VB.TextBox TB_ICMS 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   600
      TabIndex        =   16
      Text            =   "0000000000100"
      Top             =   4320
      Width           =   4935
   End
   Begin VB.TextBox TB_Resevado 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1080
      TabIndex        =   15
      Text            =   "(parametro sem uso, reservado para o futuro)"
      Top             =   4800
      Width           =   4455
   End
   Begin VB.TextBox TB_Cpf 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   600
      TabIndex        =   14
      Text            =   "12345678900"
      Top             =   480
      Width           =   4935
   End
   Begin VB.Label Label14 
      Caption         =   "(0 - Sincrono / 1 - Assincrono)"
      Height          =   255
      Left            =   3120
      TabIndex        =   13
      Top             =   5400
      Width           =   2295
   End
   Begin VB.Label Label13 
      Caption         =   "Resposta do WebService:"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   5880
      Width           =   1935
   End
   Begin VB.Label Label12 
      Caption         =   "Sincrono/Assincrono:"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   5400
      Width           =   1695
   End
   Begin VB.Label Label11 
      Caption         =   "Reservado:"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   4920
      Width           =   855
   End
   Begin VB.Label Label10 
      Caption         =   "ICMS:"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   4440
      Width           =   855
   End
   Begin VB.Label Label9 
      Caption         =   "ISS:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   3960
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   3480
      Width           =   855
   End
   Begin VB.Label Label7 
      Caption         =   "Hora:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   3000
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "Data:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   2520
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "CCF:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   2040
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Índice Segmento:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Nome Fantasia:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "CPF:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Indique os dados do Cupom Fiscal que deseja enviar para o WebService:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5535
   End
End
Attribute VB_Name = "FR_FISCAL_eWSsEnviarCupom_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Enviar_Click()
Dim sCPF As String
sCPF = TB_Cpf.Text
Dim sNomeFantasia As String
sNomeFantasia = TB_NomeFantasia.Text
Dim sIndiceSegmento As String
sIndiceSegmento = TB_IndiceSegment.Text
Dim sCCF As String
sCCF = TB_CCF.Text
Dim sData As String
sData = TB_Data.Text
Dim sHora As String
sHora = Tb_Hora.Text
Dim sValor As String
sValor = TB_Valor.Text
Dim sISS As String
sISS = TB_ISS.Text
Dim sICMS As String
sICMS = TB_ICMS.Text
Dim sReservado As String
sReservado = " "
Dim iSyncAssync As Integer
iSyncAssync = CInt(TB_SyncAssync.Text)
Dim iRespostaWS As Integer
iRespostaWS = 0
        
iRetorno = eWsEnviarCupom_ECF_Daruma(sCPF, sNomeFantasia, sIndiceSegmento, sCCF, sData, sHora, sValor, sISS, sICMS, sReservado, iSyncAssync, iRespostaWS)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
Tb_Resposta.Text = CStr(iRespostaWS)
End Sub
