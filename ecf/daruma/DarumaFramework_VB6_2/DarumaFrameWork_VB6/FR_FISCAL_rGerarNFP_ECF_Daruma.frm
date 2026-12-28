VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FR_FISCAL_rGerarNFP_ECF_Daruma 
   Caption         =   "Método rGerarNFP_ECF_Daruma"
   ClientHeight    =   2850
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5445
   LinkTopic       =   "Form1"
   ScaleHeight     =   2850
   ScaleWidth      =   5445
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   2280
      TabIndex        =   11
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   3840
      TabIndex        =   10
      Top             =   2040
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker DT_Final 
      Height          =   375
      Left            =   3480
      TabIndex        =   9
      Top             =   480
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   130088961
      CurrentDate     =   40892
   End
   Begin MSComCtl2.DTPicker DT_Inicial 
      Height          =   375
      Left            =   1680
      TabIndex        =   8
      Top             =   480
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   130088961
      CurrentDate     =   40892
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   2280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   255
      Left            =   4680
      TabIndex        =   7
      Top             =   1440
      Width           =   495
   End
   Begin VB.TextBox TB_Caminho 
      Height          =   285
      Left            =   360
      TabIndex        =   6
      Top             =   1440
      Width           =   4215
   End
   Begin VB.TextBox TB_Final 
      Height          =   285
      Left            =   3480
      MaxLength       =   6
      TabIndex        =   2
      Top             =   480
      Width           =   1575
   End
   Begin VB.TextBox TB_Inicial 
      Height          =   285
      Left            =   1680
      MaxLength       =   6
      TabIndex        =   1
      Top             =   480
      Width           =   1575
   End
   Begin VB.ComboBox CBO_Intervalo 
      Height          =   315
      ItemData        =   "FR_FISCAL_rGerarNFP_ECF_Daruma.frx":0000
      Left            =   360
      List            =   "FR_FISCAL_rGerarNFP_ECF_Daruma.frx":000A
      TabIndex        =   0
      Text            =   "DATAM"
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Destino do Arquivo:"
      Height          =   255
      Left            =   360
      TabIndex        =   12
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Final:"
      Height          =   255
      Left            =   3480
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Inicial:"
      Height          =   255
      Left            =   1680
      TabIndex        =   4
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Por:"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "FR_FISCAL_rGerarNFP_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Tipo As String
Dim Str_Inicial As String
Dim Str_Final As String
Dim Str_RepIni As String
Dim Str_RepFim As String
Dim Str_Caminho As String
    
    
        Str_Caminho = TB_Caminho.Text
        If (TB_Caminho <> "") Then
            iRetorno = regAlterarValor_Daruma("START\LocalArquivosRelatorios", TB_Caminho)
        End If
              
        Str_Tipo = CBO_Intervalo.Text
        
        If Str_Tipo = "COO" Then
            Str_Tipo = CBO_Intervalo.Text
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text
                iRetorno = rGerarNFP_ECF_Daruma(Str_Tipo, Str_Inicial, Str_Final)
                DarumaFramework_Mostrar_Retorno_ECF (iRetono)
        Else
            Str_Tipo = CBO_Intervalo.Text
            Str_Inicial = DT_Inicial.Value
            Str_RepIni = Replace(Str_Inicial, "/", "")
            Str_Final = DT_Final.Value
            Str_RepFim = Replace(Str_Final, "/", "")
            iRetorno = rGerarNFP_ECF_Daruma(Str_Tipo, Str_RepIni, Str_RepFim)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        End If
        
            
                
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub CBO_Intervalo_Click()
If CBO_Intervalo.Text = "COO" Then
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
  StrTeste = Mid(CommonDialog1.FileName, 1, Len(CommonDialog1.FileName) - Len(CommonDialog1.FileTitle))
  TB_Caminho.Text = StrTeste
End Sub
