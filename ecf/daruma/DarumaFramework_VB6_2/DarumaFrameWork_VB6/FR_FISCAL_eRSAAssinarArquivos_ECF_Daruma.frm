VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_eRSAAssinarArquivos_ECF_Daruma 
   Caption         =   "Método eRSAAssinarArquivos_ECF_Daruma"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7950
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   7950
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   2400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   6360
      TabIndex        =   8
      Top             =   2520
      Width           =   1095
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   4920
      TabIndex        =   7
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Assinando Arquivos"
      Height          =   2175
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   7455
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Left            =   6840
         TabIndex        =   6
         Top             =   1440
         Width           =   495
      End
      Begin VB.TextBox TB_CaminhoKey 
         Height          =   285
         Left            =   120
         TabIndex        =   4
         Top             =   1440
         Width           =   6615
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   6840
         TabIndex        =   3
         Top             =   600
         Width           =   495
      End
      Begin VB.TextBox TB_CaminhoArq 
         Height          =   285
         Left            =   120
         TabIndex        =   1
         Top             =   600
         Width           =   6615
      End
      Begin VB.Label Label2 
         Caption         =   "Caminho da chave privada:"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   1200
         Width           =   3615
      End
      Begin VB.Label Label1 
         Caption         =   "Caminho do arquivo a ser assinado:"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   4215
      End
   End
End
Attribute VB_Name = "FR_FISCAL_eRSAAssinarArquivos_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_CaminhoArq As String
Dim Str_CaminhoKey As String

        Str_CaminhoArq = TB_CaminhoArq.Text
        Str_CaminhoKey = TB_CaminhoKey.Text
        
    iRetorno = eRSAAssinarArquivo_ECF_Daruma(Str_CaminhoArq, Str_CaminhoKey)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
                            
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Command1_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_CaminhoArq.Text = StrTeste
End Sub

Private Sub Command2_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_CaminhoKey.Text = StrTeste
  
End Sub
