VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_MenuFiscal_ArquivoMFD 
   Caption         =   "Método MenuFiscal_ArquivoMFD"
   ClientHeight    =   2865
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6105
   LinkTopic       =   "FR_FISCAL_MenuFiscal_ArquivoMFD"
   ScaleHeight     =   2865
   ScaleWidth      =   6105
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Gerar 
      Caption         =   "Gerar"
      Height          =   375
      Left            =   2880
      TabIndex        =   12
      Top             =   2400
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   11
      Top             =   2400
      Width           =   1455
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
      TabIndex        =   4
      Top             =   120
      Width           =   5895
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   4320
         TabIndex        =   7
         Text            =   "ddMMaaaa"
         Top             =   480
         Width           =   1335
      End
      Begin VB.TextBox TB_Inicial 
         Height          =   285
         Left            =   2760
         TabIndex        =   6
         Text            =   "ddMMaaaa"
         Top             =   480
         Width           =   1335
      End
      Begin VB.ComboBox CBO_Tipo 
         Height          =   315
         ItemData        =   "FR_FISCAL_MenuFuscal_ArquivoMFD.frx":0000
         Left            =   120
         List            =   "FR_FISCAL_MenuFuscal_ArquivoMFD.frx":000A
         TabIndex        =   5
         Text            =   "DATAM"
         Top             =   480
         Width           =   2295
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   4320
         TabIndex        =   10
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   2760
         TabIndex        =   9
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Por:"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   855
      End
   End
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
      TabIndex        =   0
      Top             =   1200
      Width           =   5895
      Begin VB.TextBox TB_CaminhoRelatorio 
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   600
         Width           =   4695
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   5160
         TabIndex        =   1
         Top             =   600
         Width           =   375
      End
      Begin VB.Label Label4 
         Caption         =   "Destino do(s) Arquivo(s):"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1935
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   120
      Top             =   2400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FR_FISCAL_MenuFiscal_ArquivoMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub



Private Sub BT_Gerar_Click()
 Dim Str_Tipo As String
 Dim Str_ArquivoAtoCotepe As String
 Dim Str_Inicial As String
 Dim Str_Final As String
 Dim Str_Relatorio As String
 
        Str_Relatorio = Str_ArquivoAtoCotepe = ""

        Str_ArquivoAtoCotepe = TB_CaminhoRelatorio.Text
        If (Str_ArquivoAtoCotepe <> "") Then

            iRetorno = regAlterarValor_Daruma("ECF\AtoCotepe\LocalArquivos", Str_ArquivoAtoCotepe)
        End If

        If (CBO_Tipo.Text = "COO") Then

            Str_Tipo = "COO"
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text

            iRetorno = rGerarRelatorio_ECF_Daruma("MFD+", Str_Tipo, Str_Inicial, Str_Final)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

            End
        ElseIf (CBO_Tipo.Text = "DATAM") Then

            Str_Tipo = "DATAM"
            Str_Inicial = DTP_DataInicial.Text
            Str_Final = DTP_DataFinal.Text

            iRetorno = rGerarRelatorio_ECF_Daruma("MFD+", Str_Tipo, Str_Inicial, Str_Final)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        End If

End Sub


Private Sub CBO_Tipo_Click()
If CBO_Tipo.ListIndex = 0 Then
    TB_Inicial.Text = "ddMMaaaa"
    TB_Final.Text = "ddMMaaaa"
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

