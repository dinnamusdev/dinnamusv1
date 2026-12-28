VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rGerarRelatorio_ECF_Daruma 
   Caption         =   "FR_FISCAL_rGerarRelatorio_ECF_Daruma"
   ClientHeight    =   5730
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4695
   LinkTopic       =   "FR_FISCAL_rGerarRelatorio_ECF_Daruma"
   ScaleHeight     =   5730
   ScaleWidth      =   4695
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   5160
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   255
      Left            =   4080
      TabIndex        =   25
      Top             =   4680
      Width           =   375
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   255
      Left            =   4080
      TabIndex        =   24
      Top             =   3600
      Width           =   375
   End
   Begin VB.CommandButton BT_Gerar 
      Caption         =   "Gerar"
      Height          =   375
      Left            =   1440
      TabIndex        =   23
      Top             =   5280
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3120
      TabIndex        =   22
      Top             =   5280
      Width           =   1455
   End
   Begin VB.Frame Frame4 
      Caption         =   "Assinar Relatórios:"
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
      TabIndex        =   19
      Top             =   4080
      Width           =   4455
      Begin VB.TextBox TB_LocalChavePrivada 
         Height          =   285
         Left            =   120
         TabIndex        =   20
         Text            =   "Caminho da Chave para Assinatura"
         Top             =   600
         Width           =   3735
      End
      Begin VB.Label Label5 
         Caption         =   "Caminho da chave gerada pelo puttyGen:"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   360
         Width           =   3615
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
      Height          =   975
      Left            =   120
      TabIndex        =   16
      Top             =   3000
      Width           =   4455
      Begin VB.TextBox TB_CaminhoRelatorio 
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Text            =   "Caminho do Arquivo"
         Top             =   600
         Width           =   3735
      End
      Begin VB.Label Label4 
         Caption         =   "Destino do(s) Arquivo(s):"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   1935
      End
   End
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
      Left            =   1560
      TabIndex        =   14
      Text            =   "ddMMaaaa"
      Top             =   2400
      Width           =   1215
   End
   Begin VB.ComboBox CBO_Intervalo 
      Height          =   315
      ItemData        =   "FR_FISCAL_rGerarRelatorio_ECF_Daruma.frx":0000
      Left            =   240
      List            =   "FR_FISCAL_rGerarRelatorio_ECF_Daruma.frx":0010
      TabIndex        =   13
      Text            =   "DATAM"
      Top             =   2400
      Width           =   1215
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
      TabIndex        =   9
      Top             =   1920
      Width           =   4455
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   3000
         TabIndex        =   15
         Text            =   "ddMMaaaa"
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   3000
         TabIndex        =   12
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   1440
         TabIndex        =   11
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Por:"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   855
      End
   End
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
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin VB.CheckBox CHK_Sintegra 
         Caption         =   "Sintegra"
         Height          =   495
         Left            =   3120
         TabIndex        =   8
         Top             =   600
         Width           =   975
      End
      Begin VB.CheckBox CHK_TDM 
         Caption         =   "TDM"
         Height          =   495
         Left            =   3120
         TabIndex        =   7
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox CHK_EAD 
         Caption         =   "[EAD]"
         Height          =   495
         Left            =   1560
         TabIndex        =   6
         Top             =   960
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFPTDM 
         Caption         =   "NFPTDM"
         Height          =   495
         Left            =   1560
         TabIndex        =   5
         Top             =   600
         Width           =   1215
      End
      Begin VB.CheckBox CHK_MFD 
         Caption         =   "MFD"
         Height          =   495
         Left            =   1560
         TabIndex        =   4
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox CHK_SPED 
         Caption         =   "SPED"
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFP 
         Caption         =   "NFP"
         Height          =   495
         Left            =   120
         TabIndex        =   2
         Top             =   600
         Width           =   1215
      End
      Begin VB.CheckBox CHK_MF 
         Caption         =   "MF"
         Height          =   495
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   1215
      End
   End
End
Attribute VB_Name = "FR_FISCAL_rGerarRelatorio_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Gerar_Click()
Dim Str_Tipo, Str_ArquivoSintegra, Str_Inicial, Str_Final, Str_Relatorio As String
        Dim Cont As Integer
        
        Cont = 0
           
        If (TB_CaminhoRelatorio <> "Caminho do Arquivo") Then

            iRetorno = regAlterarValor_Daruma("START\LocalArquivosRelatorios", TB_CaminhoRelatorio)
        End If
        
        
        If (CHK_NFP.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "NFP+"
            Cont = Cont + 1
        End If
        
        If (CHK_NFPTDM.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "NFPTDM+"
            Cont = Cont + 1
        End If

        If (CHK_MF.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "MF+"
            Cont = Cont + 1
        End If

        If (CHK_MFD.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "MFD+"
            Cont = Cont + 1
        End If

        If (CHK_TDM.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "TDM+"
            Cont = Cont + 1
        End If
        If (CHK_Sintegra.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "SINTEGRA+"
            Cont = Cont + 1
        End If

        If (CHK_SPED.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "SPED+"
            Cont = Cont + 1
        End If
        
        If (CHK_EAD.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "EAD+" + TB_LocalChavePrivada.Text
            Cont = Cont + 1
        End If
        
                
        If (Cont < 2) Then
            Str_Relatorio = Left(Str_Relatorio, Len(Str_Relatorio) - 1)
        End If
        
        Str_Tipo = CBO_Intervalo.Text
        
        Str_Inicial = TB_Inicial.Text
        Str_Final = TB_Final.Text
        
        iRetorno = rGerarRelatorio_ECF_Daruma(Str_Relatorio, Str_Tipo, Str_Inicial, Str_Final)
        DarumaFramework_Mostrar_Retorno_ECF
   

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
  StrTeste = CommonDialog1.FileName
  TB_CaminhoChave.Text = StrTeste
End Sub

Private Sub Command3_Click()
If CHK_NFP.Value = 1 Then
MsgBox ("ok")
End If
If CHK_NFP.Value = 0 Then
MsgBox ("haha")
End If

End Sub

