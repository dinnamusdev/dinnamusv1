VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmRelEntrega 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Entrega"
   ClientHeight    =   3315
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4995
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3315
   ScaleWidth      =   4995
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin Crystal.CrystalReport visao 
      Left            =   2445
      Top             =   2520
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      Height          =   660
      Left            =   3255
      TabIndex        =   6
      Top             =   2430
      Width           =   1530
   End
   Begin VB.CommandButton cmdConsultar 
      Caption         =   "&Consultar"
      Height          =   660
      Left            =   240
      TabIndex        =   5
      Top             =   2445
      Width           =   1530
   End
   Begin VB.Frame Frame2 
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1020
      Left            =   135
      TabIndex        =   8
      Top             =   1275
      Width           =   4635
      Begin MSMask.MaskEdBox mskDataInicial 
         Height          =   315
         Left            =   1035
         TabIndex        =   3
         Top             =   330
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDataFinal 
         Height          =   315
         Left            =   2700
         TabIndex        =   4
         Top             =   330
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Caption         =   "A"
         Height          =   270
         Left            =   2415
         TabIndex        =   10
         Top             =   360
         Width           =   450
      End
      Begin VB.Label Label1 
         Caption         =   "De"
         Height          =   270
         Left            =   720
         TabIndex        =   9
         Top             =   390
         Width           =   870
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1050
      Left            =   135
      TabIndex        =   7
      Top             =   105
      Width           =   4635
      Begin VB.OptionButton opConf 
         Caption         =   "Conferente"
         Height          =   270
         Left            =   1800
         TabIndex        =   1
         Top             =   360
         Width           =   1185
      End
      Begin VB.OptionButton OpEnt 
         Caption         =   "Entregador"
         Height          =   270
         Left            =   3165
         TabIndex        =   2
         Top             =   360
         Width           =   1185
      End
      Begin VB.OptionButton opRespEnt 
         Caption         =   "Resp. Entrega"
         Height          =   270
         Left            =   270
         TabIndex        =   0
         Top             =   360
         Value           =   -1  'True
         Width           =   1515
      End
   End
End
Attribute VB_Name = "frmRelEntrega"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdConsultar_Click()
On Error GoTo sdjskdjsk

If Not IsDate(mskDataInicial) Or Not IsDate(mskDataFinal) Then
   MsgBox "Data inválida", vbInformation
   Exit Sub
End If

visao.ReportFileName = IIf(opRespEnt.Value, "RelEntregaResponsavel", IIf(opConf.Value, "RelEntregaConferente", "RelEntregaEntregador")) & ".rpt"
LogarRelatorio visao
visao.ParameterFields(0) = "DataInicial;Date(" & Format(mskDataInicial, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
visao.ParameterFields(1) = "DataFinal;Date(" & Format(mskDataFinal, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
visao.ParameterFields(2) = "Usuario;0;True"
visao.Action = 1





Exit Sub
sdjskdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Form_Load()
On Error GoTo DKFJDK
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
Exit Sub
DKFJDK:
MsgBox Err.Description
End Sub
