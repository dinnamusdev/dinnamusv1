VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rEfetuarDownloadMF_ECF_Daruma 
   Caption         =   "Método rEfetuarDownloadMF_ECF_Daruma"
   ClientHeight    =   1500
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5370
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   5370
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4080
      TabIndex        =   3
      Top             =   960
      Width           =   1095
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   960
      Width           =   1095
   End
   Begin VB.TextBox TB_LocalArquivos 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Text            =   "Daruma.mf"
      Top             =   480
      Width           =   5055
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   120
      Top             =   960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label1 
      Caption         =   "Nome e Extensão do arquivo:"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3015
   End
End
Attribute VB_Name = "FR_FISCAL_rEfetuarDownloadMF_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Enviar_Click()
Dim Str_Caminho As String
Str_Caminho = TB_LocalArquivos.Text
If (TB_LocalArquivo = "") Then
MsgBox "Preencha o nome e a extensão do arquivo!", vbInformation, "Daruma DLL Framework"
End If
        
iRetorno = rEfetuarDownloadMF_ECF_Daruma(Str_Caminho)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

