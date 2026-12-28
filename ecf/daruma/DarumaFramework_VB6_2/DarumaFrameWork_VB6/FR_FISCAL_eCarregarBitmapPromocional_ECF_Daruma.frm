VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_eCarregarBitmapPromocional_ECF_Daruma 
   Caption         =   "Método eCarregarBitmapPromocional_ECF_Daruma"
   ClientHeight    =   1935
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6075
   LinkTopic       =   "Form1"
   ScaleHeight     =   1935
   ScaleWidth      =   6075
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   480
      Top             =   1440
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5280
      TabIndex        =   4
      Top             =   240
      Width           =   615
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   3
      Top             =   1320
      Width           =   1215
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2640
      TabIndex        =   2
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox TB_Indice 
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Text            =   "1"
      Top             =   720
      Width           =   3255
   End
   Begin VB.TextBox TB_Path 
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Text            =   "C:\Logo.bmp"
      Top             =   240
      Width           =   3255
   End
   Begin VB.Label Label2 
      Caption         =   "Indice:"
      Height          =   255
      Left            =   1320
      TabIndex        =   6
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Path do arquivo.bmp: "
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   240
      Width           =   1695
   End
End
Attribute VB_Name = "FR_FISCAL_eCarregarBitmapPromocional_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Enviar_Click()
Dim Str_Path As String
Dim Str_Indice As String
Dim Str_Orientacao As String

    Str_Path = TB_Path.Text
    Str_Indice = TB_indice.Text
    Str_Orientacao = "000"

    iRetorno = eCarregarBitmapPromocional_ECF_Daruma(Str_Path, Str_Indice, Str_Orientacao)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Text1_Change()

End Sub

Private Sub Command1_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_Path.Text = StrTeste
End Sub
