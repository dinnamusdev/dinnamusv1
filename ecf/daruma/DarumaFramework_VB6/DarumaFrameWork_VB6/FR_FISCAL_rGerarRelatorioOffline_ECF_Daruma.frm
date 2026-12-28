VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma 
   Caption         =   "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma"
   ClientHeight    =   5865
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4665
   LinkTopic       =   "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma"
   ScaleHeight     =   5865
   ScaleWidth      =   4665
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Relatório:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   4455
      Begin VB.CheckBox CHK_MF 
         Caption         =   "MF"
         Height          =   495
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFP 
         Caption         =   "NFP"
         Height          =   495
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   1215
      End
      Begin VB.CheckBox CHK_SPED 
         Caption         =   "SPED"
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   960
         Width           =   1215
      End
      Begin VB.CheckBox CHK_MFD 
         Caption         =   "MFD"
         Height          =   495
         Left            =   1560
         TabIndex        =   11
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFPTDM 
         Caption         =   "NFPTDM"
         Height          =   495
         Left            =   1560
         TabIndex        =   10
         Top             =   600
         Width           =   1215
      End
      Begin VB.CheckBox CHK_TDM 
         Caption         =   "TDM"
         Height          =   495
         Left            =   3120
         TabIndex        =   9
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox CHK_Sintegra 
         Caption         =   "Sintegra"
         Height          =   495
         Left            =   3120
         TabIndex        =   8
         Top             =   600
         Width           =   975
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
      Height          =   975
      Left            =   120
      TabIndex        =   5
      Top             =   1920
      Width           =   4455
      Begin VB.TextBox TB_Inicial 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "dd/MM yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
         Height          =   285
         Left            =   1440
         TabIndex        =   26
         Text            =   "ddMMaaaa"
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   3000
         TabIndex        =   23
         Text            =   "ddMMaaaa"
         Top             =   480
         Width           =   1215
      End
      Begin VB.ComboBox CBO_Intervalo 
         Height          =   315
         ItemData        =   "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma.frx":0000
         Left            =   120
         List            =   "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma.frx":0010
         TabIndex        =   15
         Text            =   "DATAM"
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   1440
         TabIndex        =   25
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   3000
         TabIndex        =   24
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Por:"
         Height          =   255
         Left            =   120
         TabIndex        =   6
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
      Height          =   2295
      Left            =   120
      TabIndex        =   2
      Top             =   3000
      Width           =   4455
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Left            =   3960
         TabIndex        =   22
         Top             =   1800
         Width           =   375
      End
      Begin VB.TextBox TB_ArquivoInformacoes 
         Height          =   285
         Left            =   120
         TabIndex        =   20
         Top             =   1800
         Width           =   3735
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Left            =   3960
         TabIndex        =   19
         Top             =   1200
         Width           =   375
      End
      Begin VB.TextBox TB_ArquivoMFD 
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Top             =   1200
         Width           =   3735
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   3960
         TabIndex        =   16
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox TB_ArquivoMF 
         Height          =   285
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   3735
      End
      Begin VB.Label Label6 
         Caption         =   "Arquivo Informações:"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   1560
         Width           =   1935
      End
      Begin VB.Label Label5 
         Caption         =   "Arquivo MFD:"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label Label4 
         Caption         =   "Arquivo MF:"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1935
      End
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   5400
      Width           =   1455
   End
   Begin VB.CommandButton BT_Gerar 
      Caption         =   "Gerar"
      Height          =   375
      Left            =   1440
      TabIndex        =   0
      Top             =   5400
      Width           =   1455
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   5280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub CBO_Intervalo_Click()
If CBO_Intervalo.ListIndex = 2 Or CBO_Intervalo.ListIndex = 3 Then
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

Private Sub Command2_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = Mid(CommonDialog1.FileName, 1, Len(CommonDialog1.FileName) - Len(CommonDialog1.FileTitle))
  TB_CaminhoRelatorio.Text = StrTeste
End Sub

Private Sub Command3_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = Mid(CommonDialog1.FileName, 1, Len(CommonDialog1.FileName) - Len(CommonDialog1.FileTitle))
  TB_CaminhoRelatorio.Text = StrTeste
End Sub

Private Sub Frame4_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

