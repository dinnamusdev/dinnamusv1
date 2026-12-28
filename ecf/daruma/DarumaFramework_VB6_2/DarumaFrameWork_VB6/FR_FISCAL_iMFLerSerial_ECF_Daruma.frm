VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FR_FISCAL_iMFLerSerial_ECF_Daruma 
   Caption         =   "Método iMFLerSerial_ECF_Daruma"
   ClientHeight    =   4140
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5700
   LinkTopic       =   "FR_FISCAL_iMFLerSerial_ECF_Daruma"
   ScaleHeight     =   4140
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   3480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame3 
      Caption         =   "Destino do Arquivo"
      Height          =   1095
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   5415
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   4560
         TabIndex        =   13
         Top             =   480
         Width           =   615
      End
      Begin VB.TextBox TB_Caminho 
         Height          =   285
         Left            =   240
         TabIndex        =   12
         Top             =   480
         Width           =   4215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Completa ou Simplificada"
      Height          =   855
      Left            =   120
      TabIndex        =   8
      Top             =   1200
      Width           =   5415
      Begin VB.OptionButton Opt_Completa 
         Caption         =   "Completa"
         Height          =   255
         Left            =   1320
         TabIndex        =   10
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton Opt_Simples 
         Caption         =   "Simplificada"
         Height          =   255
         Left            =   3000
         TabIndex        =   9
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Intervalo"
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   5415
      Begin MSComCtl2.DTPicker DT_Final 
         Height          =   255
         Left            =   3600
         TabIndex        =   7
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   450
         _Version        =   393216
         Format          =   130088961
         CurrentDate     =   40900
      End
      Begin MSComCtl2.DTPicker DT_Inicial 
         Height          =   255
         Left            =   1800
         TabIndex        =   6
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   450
         _Version        =   393216
         Format          =   130088961
         CurrentDate     =   40900
      End
      Begin VB.ComboBox CBO_Intervalo 
         Height          =   315
         ItemData        =   "FR_FISCAL_iMFLerSerial_ECF_Daruma.frx":0000
         Left            =   240
         List            =   "FR_FISCAL_iMFLerSerial_ECF_Daruma.frx":000A
         TabIndex        =   5
         Text            =   "DATA"
         Top             =   360
         Width           =   1335
      End
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   3600
         MaxLength       =   6
         TabIndex        =   4
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox TB_Inicial 
         Height          =   285
         Left            =   1800
         MaxLength       =   6
         TabIndex        =   3
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   1
      Top             =   3600
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   3600
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iMFLerSerial_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_Parametro_Inicial As String
 Dim Str_Parametro_Final As String
 Dim Str_IData As String
 Dim Str_FData As String
 Dim Str_RepIni As String
 Dim Str_RepFim As String
 
    If (TB_CaminhoRelatorio <> "") Then
        iRetorno = regAlterarValor_Daruma("START\LocalArquivosRelatorios", TB_Caminho)
    End If
 
 
    If Opt_Completa.Value = True Then
        iRetorno = regAlterarValor_Daruma("ECF\LMFCompleta", "1")
    End If
    
    If Opt_Simples.Value = True Then
        iRetorno = regAlterarValor_Daruma("ECF\LMFCompleta", "0")
    End If
    
    
    If CBO_Intervalo.Text = "CRZ" Then
        Str_Parametro_Inicial = TB_Inicial.Text
        Str_Parametro_Final = TB_Final.Text
        iRetorno = iMFLerSerial_ECF_Daruma(Str_Parametro_Inicial, Str_Parametro_Final)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    Else
        Str_Parametro_Inicial = DT_Inicial.Value
        Str_RepIni = Format(Str_Parametro_Inicial, "dd/MM/yy")
        Str_IData = Replace(Str_RepIni, "/", "")
        Str_Parametro_Final = DT_Final.Value
        Str_RepFim = Format(Str_Parametro_Final, "dd/MM/yy")
        Str_FData = Replace(Str_RepFim, "/", "")
        iRetorno = iMFLerSerial_ECF_Daruma(Str_IData, Str_FData)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    End If
        
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub CBO_Intervalo_Click()
If CBO_Intervalo.Text = "CRZ" Then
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
