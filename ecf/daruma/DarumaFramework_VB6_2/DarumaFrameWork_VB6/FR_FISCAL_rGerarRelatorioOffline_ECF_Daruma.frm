VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma 
   Caption         =   "Método rGerarRelatorioOffline_ECF_Daruma"
   ClientHeight    =   7995
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5655
   LinkTopic       =   "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma"
   ScaleHeight     =   7995
   ScaleWidth      =   5655
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command4 
      Caption         =   "..."
      Height          =   255
      Left            =   5040
      TabIndex        =   44
      Top             =   4560
      Width           =   375
   End
   Begin VB.Frame param_sped 
      Caption         =   "Entre com os valores para PIS e COFINS:"
      Height          =   975
      Left            =   120
      TabIndex        =   37
      Top             =   1800
      Visible         =   0   'False
      Width           =   5415
      Begin VB.TextBox pis 
         Height          =   285
         Left            =   960
         TabIndex        =   39
         Top             =   480
         Width           =   855
      End
      Begin VB.TextBox cofins 
         Height          =   285
         Left            =   3720
         TabIndex        =   38
         Top             =   480
         Width           =   855
      End
      Begin VB.Label Label11 
         Caption         =   "PIS:"
         Height          =   255
         Left            =   600
         TabIndex        =   43
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label10 
         Caption         =   "%"
         Height          =   255
         Left            =   1920
         TabIndex        =   42
         Top             =   480
         Width           =   375
      End
      Begin VB.Label Label8 
         Caption         =   "COFINS:"
         Height          =   255
         Left            =   3000
         TabIndex        =   41
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label9 
         Caption         =   "%"
         Height          =   255
         Left            =   4680
         TabIndex        =   40
         Top             =   480
         Width           =   495
      End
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
      TabIndex        =   34
      Top             =   3960
      Width           =   5415
      Begin VB.TextBox TB_LocalChavePrivada 
         Height          =   285
         Left            =   120
         TabIndex        =   35
         Top             =   600
         Width           =   4695
      End
      Begin VB.Label Label7 
         Caption         =   "Caminho da chave gerada pelo puttyGen:"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   360
         Width           =   3615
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
      TabIndex        =   21
      Top             =   0
      Width           =   5415
      Begin VB.CheckBox CHK_RZ 
         Caption         =   "RZ"
         Height          =   495
         Left            =   4200
         TabIndex        =   33
         Top             =   840
         Width           =   975
      End
      Begin VB.CheckBox CHK_HORA 
         Caption         =   "HORA"
         Height          =   255
         Left            =   2160
         TabIndex        =   32
         Top             =   1320
         Width           =   975
      End
      Begin VB.CheckBox CHK_VIVANOTA 
         Caption         =   "VIVANOTA"
         Height          =   255
         Left            =   2160
         TabIndex        =   31
         Top             =   960
         Width           =   1335
      End
      Begin VB.CheckBox CHK_DATA 
         Caption         =   "DATA"
         Height          =   255
         Left            =   240
         TabIndex        =   30
         Top             =   1320
         Width           =   975
      End
      Begin VB.CheckBox CHK_MF 
         Caption         =   "MF"
         Height          =   255
         Left            =   240
         TabIndex        =   29
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFP 
         Caption         =   "NFP"
         Height          =   495
         Left            =   240
         TabIndex        =   28
         Top             =   480
         Width           =   1215
      End
      Begin VB.CheckBox CHK_SPED 
         Caption         =   "SPED"
         Height          =   495
         Left            =   240
         TabIndex        =   27
         Top             =   840
         Width           =   1215
      End
      Begin VB.CheckBox CHK_MFD 
         Caption         =   "MFD"
         Height          =   495
         Left            =   2160
         TabIndex        =   26
         Top             =   120
         Width           =   1215
      End
      Begin VB.CheckBox CHK_NFPTDM 
         Caption         =   "NFPTDM"
         Height          =   495
         Left            =   2160
         TabIndex        =   25
         Top             =   480
         Width           =   1215
      End
      Begin VB.CheckBox CHK_EAD 
         Caption         =   "[EAD]"
         Height          =   255
         Left            =   4200
         TabIndex        =   24
         Top             =   1320
         Width           =   975
      End
      Begin VB.CheckBox CHK_TDM 
         Caption         =   "TDM"
         Height          =   495
         Left            =   4200
         TabIndex        =   23
         Top             =   120
         Width           =   735
      End
      Begin VB.CheckBox CHK_Sintegra 
         Caption         =   "Sintegra"
         Height          =   495
         Left            =   4200
         TabIndex        =   22
         Top             =   480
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
      Top             =   2880
      Width           =   5415
      Begin MSComCtl2.DTPicker DT_Final 
         Height          =   375
         Left            =   3840
         TabIndex        =   20
         Top             =   480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   135069697
         CurrentDate     =   40889
      End
      Begin MSComCtl2.DTPicker DT_Inicial 
         Height          =   375
         Left            =   2160
         TabIndex        =   19
         Top             =   480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   135069697
         CurrentDate     =   40889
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
         Left            =   2280
         MaxLength       =   6
         TabIndex        =   18
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   3840
         MaxLength       =   6
         TabIndex        =   15
         Top             =   480
         Width           =   1215
      End
      Begin VB.ComboBox CBO_Intervalo 
         Height          =   315
         ItemData        =   "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma.frx":0000
         Left            =   120
         List            =   "FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma.frx":000D
         TabIndex        =   7
         Text            =   "DATAM"
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   2160
         TabIndex        =   17
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   3840
         TabIndex        =   16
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
      Caption         =   "Gerar a partir de::"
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
      Top             =   5040
      Width           =   5415
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Left            =   4920
         TabIndex        =   14
         Top             =   1800
         Width           =   375
      End
      Begin VB.TextBox TB_ArquivoInformacoes 
         Height          =   285
         Left            =   120
         TabIndex        =   12
         Top             =   1800
         Width           =   4695
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Left            =   4920
         TabIndex        =   11
         Top             =   1200
         Width           =   375
      End
      Begin VB.TextBox TB_ArquivoMFD 
         Height          =   285
         Left            =   120
         TabIndex        =   9
         Top             =   1200
         Width           =   4695
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   4920
         TabIndex        =   8
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox TB_ArquivoMF 
         Height          =   285
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   4695
      End
      Begin VB.Label Label6 
         Caption         =   "Arquivo Informações:"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   1560
         Width           =   1935
      End
      Begin VB.Label Label5 
         Caption         =   "Arquivo MFD:"
         Height          =   255
         Left            =   120
         TabIndex        =   10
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
      Left            =   3960
      TabIndex        =   1
      Top             =   7440
      Width           =   1575
   End
   Begin VB.CommandButton BT_Gerar 
      Caption         =   "Gerar Relatório"
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   7440
      Width           =   1695
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   480
      Top             =   7440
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

Private Sub BT_Gerar_Click()
Dim Str_Tipo As String
Dim Str_ArquivoSintegra As String
Dim Str_Inicial As String
Dim Str_Final As String
Dim Str_Relatorio As String
Dim Str_ArqMF As String
Dim Str_ArqMFD As String
Dim Str_ArqInfo As String
Dim Str_RepIni As String
Dim Str_RepFim As String
Dim Cont As Integer
        
        Cont = 0
        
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
        
        
If (CHK_EAD.Value = 1) Then
Str_Relatorio = Str_Relatorio + "[EAD]" + TB_LocalChavePrivada.Text
Cont = Cont + 1
End If
             
If (Cont < 2) Then
Str_Relatorio = Left(Str_Relatorio, Len(Str_Relatorio) - 1)
End If
        
        
Str_ArqMF = TB_ArquivoMF.Text
Str_ArqMFD = TB_ArquivoMFD.Text
Str_ArqInfo = TB_ArquivoInformacoes.Text
        
        
If (Str_ArqMF = "") Then
    Str_ArqMF = " "
End If
        

If (Str_ArqMFD = "") Then
     Str_ArqMFD = " "
End If
        
If (Str_ArqInfo = "") Then
    Str_ArqInfo = " "
End If
        
If CBO_Intervalo.Text = "COO" Or CBO_Intervalo.Text = "CRZ" Then
    Str_Tipo = CBO_Intervalo.Text
    Str_Inicial = TB_Inicial.Text
    Str_Final = TB_Final.Text
    iRetorno = rGerarRelatorioOffline_ECF_Daruma(Str_Relatorio, Str_Tipo, Str_Inicial, Str_Final, Str_ArqMF, Str_ArqMFD, Str_ArqInfo)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
            Str_Tipo = CBO_Intervalo.Text
            Str_Inicial = DT_Inicial.Value
            Str_RepIni = Replace(Str_Inicial, "/", "")
            Str_Final = DT_Final.Value
            Str_RepFim = Replace(Str_Final, "/", "")
            iRetorno = rGerarRelatorioOffline_ECF_Daruma(Str_Relatorio, Str_Tipo, Str_RepIni, Str_RepFim, Str_ArqMF, Str_ArqMFD, Str_ArqInfo)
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

Private Sub Command1_Click()
Dim StrTeste As String
  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_ArquivoMF.Text = StrTeste
  
End Sub

Private Sub Command2_Click()
Dim StrTeste As String
  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_ArquivoMFD.Text = StrTeste
End Sub

Private Sub Command3_Click()
Dim StrTeste As String
  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_ArquivoInformacoes.Text = StrTeste
End Sub

Private Sub Command4_Click()
Dim StrTeste As String
CommonDialog1.ShowOpen
StrTeste = CommonDialog1.FileName
TB_LocalChavePrivada.Text = StrTeste
End Sub
