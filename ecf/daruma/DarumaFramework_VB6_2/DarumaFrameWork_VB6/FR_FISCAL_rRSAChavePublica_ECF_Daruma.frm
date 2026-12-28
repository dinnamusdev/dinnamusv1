VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rRSAChavePublica_ECF_Daruma 
   Caption         =   "Método rRSAChavePublica_ECF_Daruma"
   ClientHeight    =   4605
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7815
   LinkTopic       =   "Form1"
   ScaleHeight     =   4605
   ScaleWidth      =   7815
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   360
      Top             =   3960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   6360
      TabIndex        =   9
      Top             =   3840
      Width           =   1095
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   4920
      TabIndex        =   8
      Top             =   3840
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Chave Publica"
      Height          =   3495
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   7335
      Begin VB.TextBox TB_Expoente 
         Height          =   495
         Left            =   120
         TabIndex        =   4
         Top             =   2880
         Width           =   7095
      End
      Begin VB.TextBox TB_ChavePublica 
         Height          =   1125
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   3
         Top             =   1320
         Width           =   7095
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   6720
         TabIndex        =   2
         Top             =   600
         Width           =   495
      End
      Begin VB.TextBox TB_CaminhoKey 
         Height          =   285
         Left            =   120
         TabIndex        =   1
         Top             =   600
         Width           =   6495
      End
      Begin VB.Label Label3 
         Caption         =   "Expoente retornado:"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   2640
         Width           =   3735
      End
      Begin VB.Label Label2 
         Caption         =   "Chave Publica retornada:"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   1080
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Caminho da chave privada:"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   360
         Width           =   3015
      End
   End
End
Attribute VB_Name = "FR_FISCAL_rRSAChavePublica_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_CaminhoKey As String
Dim Str_ChavePublica As String
Dim Str_Expoente As String
        
        Str_CaminhoKey = TB_CaminhoKey.Text
        Str_ChavePublica = Space(256)
        Str_Expoente = Space(256)
        
    iRetorno = rRSAChavePublica_ECF_Daruma(Str_CaminhoKey, Str_ChavePublica, Str_Expoente)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
       
    TB_ChavePublica.Text = Str_ChavePublica
    TB_Expoente.Text = Str_Expoente
       
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Command1_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_CaminhoKey.Text = StrTeste
End Sub

