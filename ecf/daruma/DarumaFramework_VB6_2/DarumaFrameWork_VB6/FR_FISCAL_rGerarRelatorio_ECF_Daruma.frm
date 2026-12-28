VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FR_FISCAL_rGerarRelatorio_ECF_Daruma 
   Caption         =   "Método rGerarRelatorio_ECF_Daruma"
   ClientHeight    =   6900
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5655
   LinkTopic       =   "FR_FISCAL_rGerarRelatorio_ECF_Daruma"
   ScaleHeight     =   6900
   ScaleWidth      =   5655
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox CHK_DATA 
      Caption         =   "DATA"
      Height          =   255
      Left            =   240
      TabIndex        =   42
      Top             =   1440
      Width           =   975
   End
   Begin VB.CheckBox CHK_HORA 
      Caption         =   "HORA"
      Height          =   255
      Left            =   1560
      TabIndex        =   41
      Top             =   1440
      Width           =   975
   End
   Begin VB.CheckBox CHK_VIVANOTA 
      Caption         =   "VIVANOTA"
      Height          =   255
      Left            =   1560
      TabIndex        =   40
      Top             =   1080
      Width           =   1335
   End
   Begin VB.CheckBox CHK_ESPELHO 
      Caption         =   "ESPELHO"
      Height          =   255
      Left            =   4320
      TabIndex        =   39
      Top             =   1080
      Width           =   1095
   End
   Begin VB.CheckBox CHK_LMFS 
      Caption         =   "LMFS"
      Height          =   495
      Left            =   4320
      TabIndex        =   38
      Top             =   240
      Width           =   975
   End
   Begin VB.CheckBox CHK_LMFC 
      Caption         =   "LMFC"
      Height          =   495
      Left            =   4320
      TabIndex        =   37
      Top             =   600
      Width           =   975
   End
   Begin VB.CheckBox CHK_RZ 
      Caption         =   "RZ"
      Height          =   495
      Left            =   3000
      TabIndex        =   36
      Top             =   960
      Width           =   975
   End
   Begin VB.CommandButton BT_baixonivel 
      Caption         =   "Baixo Nível"
      Height          =   375
      Left            =   120
      TabIndex        =   35
      Top             =   6360
      Width           =   1695
   End
   Begin VB.Frame param_sped 
      Caption         =   "Entre com os valores para PIS e COFINS:"
      Height          =   975
      Left            =   120
      TabIndex        =   28
      Top             =   1920
      Visible         =   0   'False
      Width           =   5415
      Begin VB.TextBox cofins 
         Height          =   285
         Left            =   3720
         TabIndex        =   33
         Top             =   480
         Width           =   855
      End
      Begin VB.TextBox pis 
         Height          =   285
         Left            =   960
         TabIndex        =   30
         Top             =   480
         Width           =   855
      End
      Begin VB.Label Label9 
         Caption         =   "%"
         Height          =   255
         Left            =   4680
         TabIndex        =   34
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label8 
         Caption         =   "COFINS:"
         Height          =   255
         Left            =   3000
         TabIndex        =   32
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "%"
         Height          =   255
         Left            =   1920
         TabIndex        =   31
         Top             =   480
         Width           =   375
      End
      Begin VB.Label Label6 
         Caption         =   "PIS:"
         Height          =   255
         Left            =   600
         TabIndex        =   29
         Top             =   480
         Width           =   615
      End
   End
   Begin MSComCtl2.DTPicker DT_Inicial 
      Height          =   375
      Left            =   2280
      TabIndex        =   26
      Top             =   3480
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   135069697
      CurrentDate     =   40886
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   6240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   255
      Left            =   5040
      TabIndex        =   25
      Top             =   5760
      Width           =   375
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   255
      Left            =   5040
      TabIndex        =   24
      Top             =   4680
      Width           =   375
   End
   Begin VB.CommandButton BT_Gerar 
      Caption         =   "Gerar Relatório"
      Height          =   375
      Left            =   2040
      TabIndex        =   23
      Top             =   6360
      Width           =   1695
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   22
      Top             =   6360
      Width           =   1575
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
      Top             =   5160
      Width           =   5415
      Begin VB.TextBox TB_LocalChavePrivada 
         Height          =   285
         Left            =   120
         TabIndex        =   20
         Top             =   600
         Width           =   4695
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
      Top             =   4080
      Width           =   5415
      Begin VB.TextBox TB_CaminhoRelatorio 
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Top             =   600
         Width           =   4695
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
      Enabled         =   0   'False
      Height          =   285
      Left            =   2400
      MaxLength       =   8
      TabIndex        =   14
      Top             =   3480
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ComboBox CBO_Intervalo 
      Height          =   315
      ItemData        =   "FR_FISCAL_rGerarRelatorio_ECF_Daruma.frx":0000
      Left            =   240
      List            =   "FR_FISCAL_rGerarRelatorio_ECF_Daruma.frx":000D
      TabIndex        =   13
      Text            =   "DATAM"
      Top             =   3480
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
      Height          =   975
      Left            =   120
      TabIndex        =   9
      Top             =   3000
      Width           =   5415
      Begin MSComCtl2.DTPicker DT_Final 
         Height          =   375
         Left            =   3840
         TabIndex        =   27
         Top             =   480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   135069697
         CurrentDate     =   40886
      End
      Begin VB.TextBox TB_Final 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3960
         MaxLength       =   8
         TabIndex        =   15
         Top             =   480
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   3840
         TabIndex        =   12
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   2160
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
      Width           =   5415
      Begin VB.CheckBox CHK_Sintegra 
         Caption         =   "Sintegra"
         Height          =   495
         Left            =   2880
         TabIndex        =   8
         Top             =   480
         Width           =   975
      End
      Begin VB.CheckBox CHK_TDM 
         Caption         =   "TDM"
         Height          =   495
         Left            =   2880
         TabIndex        =   7
         Top             =   120
         Width           =   735
      End
      Begin VB.CheckBox CHK_EAD 
         Caption         =   "[EAD]"
         Height          =   255
         Left            =   2880
         TabIndex        =   6
         Top             =   1320
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFPTDM 
         Caption         =   "NFPTDM"
         Height          =   495
         Left            =   1440
         TabIndex        =   5
         Top             =   480
         Width           =   1215
      End
      Begin VB.CheckBox CHK_MFD 
         Caption         =   "MFD"
         Height          =   495
         Left            =   1440
         TabIndex        =   4
         Top             =   120
         Width           =   1215
      End
      Begin VB.CheckBox CHK_SPED 
         Caption         =   "SPED"
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   840
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFP 
         Caption         =   "NFP"
         Height          =   495
         Left            =   120
         TabIndex        =   2
         Top             =   480
         Width           =   1215
      End
      Begin VB.CheckBox CHK_MF 
         Caption         =   "MF"
         Height          =   255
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

Private Sub BT_baixonivel_Click()
Dim Str_Indice As String
Str_Indice = InputBox("Entre com o Indice desejado:", "Daruma Framework", "CF_Abrir+CF_Item")

Dim Str_Tipo As String, Str_Caminho As String, Str_Inicial As String, Str_Final As String, Str_RepIni As String, Str_RepFim As String
Str_Caminho = TB_CaminhoRelatorio.Text
If (TB_CaminhoRelatorio <> "") Then
iRetorno = regAlterarValor_Daruma("START\LocalArquivosRelatorios", TB_CaminhoRelatorio.Text)
End If

If Str_Tipo = "COO" Or Str_Tipo = "CRZ" Then
MsgBox "Gere apenas por Data!", vbInformation, "DarumaFramework"
Else
Str_Tipo = "DATAM"
Str_Inicial = DT_Inicial.Value
Str_RepIni = Replace(Str_Inicial, "/", "")
Str_Final = DT_Final.Value
Str_RepFim = Replace(Str_Final, "/", "")
iRetorno = rGerarRelatorio_ECF_Daruma(Str_Indice, Str_Tipo, Str_Inicial, Str_Final)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End If
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Gerar_Click()
Dim Str_Tipo As String
Dim Str_ArquivoSintegra As String
Dim Str_ArquivoNFP As String
Dim Str_Relatorio As String
Dim Str_pis As String
Dim Str_cofins As String
Dim Cont As Integer

Dim Str_Inicial As String
Dim Str_Final As String
Dim Str_Caminho As String
Dim Str_RepIni As String
Dim Str_RepFim As String


        Cont = 0
        Str_Caminho = TB_CaminhoRelatorio.Text
        If (TB_CaminhoRelatorio <> "") Then
            iRetorno = regAlterarValor_Daruma("START\LocalArquivosRelatorios", TB_CaminhoRelatorio.Text)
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
            If (pis.Text <> "" And cofins.Text <> "") Then
            Str_pis = Trim(pis.Text)
            Str_cofins = Trim(cofins.Text)
            Str_Relatorio = Str_Relatorio + "SPED[" + Str_pis + ";" + Str_cofins + "]" + "]"
            Cont = Cont + 1
                Else
                Str_Relatorio = Str_Relatorio + "SPED0"
                Cont = Cont + 1
            End If
        End If
        
        If (CHK_DATA.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "[DATA]+"
            Cont = Cont + 1
        End If
        
        If (CHK_HORA.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "[HORA]+"
            Cont = Cont + 1
        End If
        
        If (CHK_VIVANOTA.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "VIVANOTA+"
            Cont = Cont + 1
        End If
        
         If (CHK_RZ.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "RZ+"
            Cont = Cont + 1
        End If
        
         If (CHK_LMFC.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "LMFC+"
            Cont = Cont + 1
        End If
        
         If (CHK_LMFS.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "LMFS+"
            Cont = Cont + 1
        End If
        
         If (CHK_ESPELHO.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "ESPELHO+"
            Cont = Cont + 1
        End If
        
        If (CHK_EAD.Value = 1) Then
            Str_Relatorio = Str_Relatorio + "[EAD]" + TB_LocalChavePrivada.Text
            Cont = Cont + 1
        End If
        
                
        If (Cont < 2) Then
            Str_Relatorio = Left(Str_Relatorio, Len(Str_Relatorio) - 1)
        End If
        
        Str_Tipo = CBO_Intervalo.Text
        
        If Str_Tipo = "COO" Or Str_Tipo = "CRZ" Then
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text
                iRetorno = rGerarRelatorio_ECF_Daruma(Str_Relatorio, Str_Tipo, Str_Inicial, Str_Final)
                DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
            Str_Inicial = DT_Inicial.Value
            Str_RepIni = Replace(Str_Inicial, "/", "")
            Str_Final = DT_Final.Value
            Str_RepFim = Replace(Str_Final, "/", "")
                iRetorno = rGerarRelatorio_ECF_Daruma(Str_Relatorio, Str_Tipo, Str_RepIni, Str_RepFim)
                DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        End If
          

End Sub

Private Sub CBO_Intervalo_Click()
If CBO_Intervalo.Text = "COO" Or CBO_Intervalo.Text = "CRZ" Then
    DT_Inicial.Visible = False
    DT_Inicial.Enabled = False
    DT_Final.Visible = False
    DT_Final.Enabled = False
    TB_Inicial.Enabled = True
    TB_Inicial.Visible = True
    TB_Final.Enabled = True
    TB_Final.Visible = True
Else
    DT_Inicial.Visible = True
    DT_Inicial.Enabled = True
    DT_Final.Visible = True
    DT_Final.Enabled = True
    TB_Inicial.Enabled = False
    TB_Inicial.Visible = False
    TB_Final.Enabled = False
    TB_Final.Visible = False
End If
End Sub



Private Sub CHK_Sintegra_Click()
    If CHK_Sintegra.Value = 1 Then
        FR_FISCAL_ParametrizacaoSintegra.Show
    End If
End Sub

Private Sub CHK_SPED_Click()
If (CHK_SPED.Value = "1") Then
param_sped.Visible = True
Else
param_sped.Visible = False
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
  TB_LocalChavePrivada.Text = StrTeste
End Sub
