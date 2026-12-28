VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rLeituraXCustomizada_ECF_Daruma 
   Caption         =   "Método rLeituraXCustomizada_ECF_Daruma"
   ClientHeight    =   2535
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5610
   LinkTopic       =   "Form1"
   ScaleHeight     =   2535
   ScaleWidth      =   5610
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   255
      Left            =   4920
      TabIndex        =   4
      Top             =   960
      Width           =   495
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   360
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   4080
      TabIndex        =   2
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   2640
      TabIndex        =   1
      Top             =   1800
      Width           =   1335
   End
   Begin VB.TextBox TB_Caminho 
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   4575
   End
   Begin VB.Label Label1 
      Caption         =   "Salvar LeituraX Arquivo em:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   720
      Width           =   2055
   End
End
Attribute VB_Name = "FR_FISCAL_rLeituraXCustomizada_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Caminho As String

    Str_Caminho = TB_Caminho.Text
    
iRetorno = rLeituraXCustomizada_ECF_Daruma(Str_Caminho)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Command1_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = Mid(CommonDialog1.FileName, 1, Len(CommonDialog1.FileName) - Len(CommonDialog1.FileTitle))
  TB_Caminho.Text = StrTeste
End Sub
