VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma 
   Caption         =   "FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma"
   ClientHeight    =   2835
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6285
   LinkTopic       =   "FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma"
   ScaleHeight     =   2835
   ScaleWidth      =   6285
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Caption         =   "Gravar Arquivo(s) em:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   9
      Top             =   1080
      Width           =   5895
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   5160
         TabIndex        =   12
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox TB_CaminhoRelatorio 
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Text            =   "Caminho do Arquivo"
         Top             =   600
         Width           =   4695
      End
      Begin VB.Label Label4 
         Caption         =   "Destino do(s) Arquivo(s):"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   360
         Width           =   1935
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Intervalo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   5895
      Begin VB.ComboBox CBO_Intervalo 
         Height          =   315
         ItemData        =   "FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma.frx":0000
         Left            =   120
         List            =   "FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma.frx":000D
         TabIndex        =   8
         Text            =   "DATAM"
         Top             =   480
         Width           =   2295
      End
      Begin VB.TextBox TB_Inicial 
         Height          =   285
         Left            =   2760
         TabIndex        =   7
         Text            =   "ddMMaa"
         Top             =   480
         Width           =   1335
      End
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   4320
         TabIndex        =   3
         Text            =   "ddMMaa"
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Por:"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   2760
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   4320
         TabIndex        =   4
         Top             =   240
         Width           =   495
      End
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   1
      Top             =   2280
      Width           =   1455
   End
   Begin VB.CommandButton BT_GerarEspelho 
      Caption         =   "Gerar"
      Height          =   375
      Left            =   2880
      TabIndex        =   0
      Top             =   2280
      Width           =   1455
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   120
      Top             =   2280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_GerarEspelho_Click()
 Dim Str_Tipo, Str_Inicial, Str_Final, Str_LocalArquivos As String
        Str_Tipo = ""
        Str_Tipo = CBO_Intervalo.Text

        If (TB_CaminhoRelatorio <> "Caminho do Arquivo") Then
            iRetorno = regAlterarValor_Daruma("START\LocalArquivosRelatorios", TB_CaminhoRelatorio)
        End If

        If (Str_Tipo = "COO") Then

            Str_Tipo = "2"
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text

            iRetorno = rGerarEspelhoMFD_ECF_Daruma(Str_Tipo, Str_Inicial, Str_Final)
            DarumaFramework_Mostrar_Retorno_ECF

            
        ElseIf (Str_Tipo = "DATA") Then

            Str_Tipo = "1"
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text

            iRetorno = rGerarEspelhoMFD_ECF_Daruma(Str_Tipo, Str_Inicial, Str_Final)
            DarumaFramework_Mostrar_Retorno_ECF

            
        ElseIf (Str_Tipo = "DATAM") Then

            Str_Tipo = "3"
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text

            iRetorno = rGerarEspelhoMFD_ECF_Daruma(Str_Tipo, Str_Inicial, Str_Final)
            DarumaFramework_Mostrar_Retorno_ECF
        End If
End Sub


Private Sub CBO_Intervalo_Click()
If CBO_Intervalo.ListIndex = 1 Or CBO_Intervalo.ListIndex = 2 Then
    TB_Inicial.Text = "ddMMaa"
    TB_Final.Text = "ddMMaa"
Else
    TB_Inicial.Text = "CCCCCC"
    TB_Final.Text = "CCCCCC"
End If
End Sub

Private Sub Command1_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = Mid(CommonDialog1.FileName, 1, Len(CommonDialog1.FileName) - Len(CommonDialog1.FileTitle))
  TB_CaminhoRelatorio.Text = StrTeste
End Sub

