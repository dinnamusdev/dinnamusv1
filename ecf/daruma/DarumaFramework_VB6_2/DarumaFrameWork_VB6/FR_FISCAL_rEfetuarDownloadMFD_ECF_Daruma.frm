VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FR_FISCAL_rEfetuarDownloadMFD_ECF_Daruma 
   Caption         =   "Método rEfetuarDownloadMFD_ECF_Daruma"
   ClientHeight    =   2550
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   ScaleHeight     =   2550
   ScaleWidth      =   5655
   StartUpPosition =   2  'CenterScreen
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
      TabIndex        =   4
      Top             =   120
      Width           =   5415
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
         Left            =   2160
         MaxLength       =   8
         TabIndex        =   11
         Top             =   480
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.ComboBox CBO_Intervalo 
         Height          =   315
         ItemData        =   "FR_FISCAL_rEfetuarDownloadMFD_ECF_Daruma.frx":0000
         Left            =   120
         List            =   "FR_FISCAL_rEfetuarDownloadMFD_ECF_Daruma.frx":000A
         TabIndex        =   10
         Text            =   "DATAM"
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   3840
         MaxLength       =   8
         TabIndex        =   6
         Top             =   480
         Visible         =   0   'False
         Width           =   1335
      End
      Begin MSComCtl2.DTPicker DT_Final 
         Height          =   375
         Left            =   3840
         TabIndex        =   5
         Top             =   480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   88604673
         CurrentDate     =   40886
      End
      Begin MSComCtl2.DTPicker DT_Inicial 
         Height          =   375
         Left            =   2160
         TabIndex        =   12
         Top             =   480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   88604673
         CurrentDate     =   40886
      End
      Begin VB.Label Label1 
         Caption         =   "Por:"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   2160
         TabIndex        =   8
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   3840
         TabIndex        =   7
         Top             =   240
         Width           =   495
      End
   End
   Begin VB.TextBox TB_Caminho 
      Height          =   285
      Left            =   120
      TabIndex        =   2
      Text            =   "Daruma.mfd"
      Top             =   1440
      Width           =   5415
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   3000
      TabIndex        =   1
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   4320
      TabIndex        =   0
      Top             =   1920
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label4 
      Caption         =   "Nome e Extensão do arquivo:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1200
      Width           =   3135
   End
End
Attribute VB_Name = "FR_FISCAL_rEfetuarDownloadMFD_ECF_Daruma"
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
        If (TB_Caminho = "") Then
        MsgBox "Preencha o nome e a extensão do arquivo!", vbInformation, "Daruma DLL Framework"
        End If
              
        Str_Tipo = CBO_Intervalo.Text
        If Str_Tipo = "COO" Then
            Str_Tipo = CBO_Intervalo.Text
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text
            iRetorno = rEfetuarDownloadMFD_ECF_Daruma(Str_Tipo, Str_Inicial, Str_Final, Str_Caminho)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
            Str_Tipo = CBO_Intervalo.Text
            Str_Inicial = DT_Inicial.Value
            Str_RepIni = Replace(Str_Inicial, "/", "")
            Str_Final = DT_Final.Value
            Str_RepFim = Replace(Str_Final, "/", "")
            iRetorno = rEfetuarDownloadMFD_ECF_Daruma(Str_Tipo, Str_RepIni, Str_RepFim, Str_Caminho)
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


