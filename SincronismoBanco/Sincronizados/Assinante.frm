VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmAssinante 
   Caption         =   "Replicador DinnamuS 1.0  - Assinante"
   ClientHeight    =   6945
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13485
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   6945
   ScaleWidth      =   13485
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame4 
      Caption         =   "Progresso"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   5160
      TabIndex        =   9
      Top             =   90
      Width           =   8205
      Begin MSComctlLib.ProgressBar bpBarraProgresso 
         Height          =   555
         Left            =   120
         TabIndex        =   10
         Top             =   255
         Width           =   3765
         _ExtentX        =   6641
         _ExtentY        =   979
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.Label status_leitura 
         Alignment       =   2  'Center
         Height          =   375
         Left            =   3960
         TabIndex        =   11
         Top             =   300
         Width           =   3930
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Histórico de recebimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1950
      Left            =   60
      TabIndex        =   7
      Top             =   4785
      Width           =   13320
      Begin MSDataGridLib.DataGrid dbgPacotesRecebidos 
         Height          =   1455
         Left            =   180
         TabIndex        =   8
         Top             =   300
         Width           =   13005
         _ExtentX        =   22939
         _ExtentY        =   2566
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "Pacote"
            Caption         =   "Pacote"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Enviado"
            Caption         =   "Enviado"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "Recebido"
            Caption         =   "Recebido"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "usuario"
            Caption         =   "Recebido Por"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1814,74
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2145,26
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   2310,236
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   6015,118
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Assinante"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   135
      TabIndex        =   4
      Top             =   60
      Width           =   3330
      Begin VB.TextBox txtNomeAssinante 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   765
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   360
         Width           =   2355
      End
      Begin VB.Label Label1 
         Caption         =   "Nome"
         Height          =   255
         Left            =   165
         TabIndex        =   5
         Top             =   390
         Width           =   1365
      End
   End
   Begin VB.Frame Frame1 
      Height          =   90
      Left            =   -105
      TabIndex        =   3
      Top             =   1095
      Width           =   13695
   End
   Begin VB.CommandButton cmdReceberPacote 
      Caption         =   "&Receber Pacote"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   3495
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   165
      Width           =   1605
   End
   Begin VB.Frame Frame5 
      Caption         =   "Log"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3420
      Left            =   90
      TabIndex        =   0
      Top             =   1290
      Width           =   13305
      Begin RichTextLib.RichTextBox rtLog 
         Height          =   3030
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   13080
         _ExtentX        =   23072
         _ExtentY        =   5345
         _Version        =   393217
         Enabled         =   -1  'True
         ReadOnly        =   -1  'True
         ScrollBars      =   3
         Appearance      =   0
         TextRTF         =   $"Assinante.frx":0000
      End
   End
End
Attribute VB_Name = "frmAssinante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bPressionouTeclaIgnorarExeccao As Boolean
Public sServidorSQLSelecionado As New ServidorSQL
Public cNomeAssinante As String
Public nCodigoAssinante As Integer
Public cChaveAssinante As String

Private Sub cmdReceberPacote_Click()
On Error GoTo asahjs

Dim cNomeArquivo As String
Dim cLocalApp As String
cLocalApp = CurDir
cNomeArquivo = BuscaArquivo(Me, "*.DTZ", CurDir, "Selecione o arquivo de transações", "*.DTZ")
ChDir cLocalApp
ChDrive cLocalApp
If Len(Trim(cNomeArquivo)) > 0 Then
   If Assinante_ReceberPacote(cNomeArquivo, "DESENVOLVEDOR", nCodigoAssinante, cChaveAssinante, sServidorSQLSelecionado, bPressionouTeclaIgnorarExeccao) Then
      MsgBox "Arquivo de transação " & UCase(Dir(cNomeArquivo)) & " recebido com sucesso !!!", vbInformation
   Else
      MsgBox "Não possível receber o arquivo de transação" & Dir(cNomeArquivo) & String(2, vbCrLf) & "Verificar log ", vbExclamation
   End If
End If


Exit Sub
asahjs:
MsgBox Err.Description
End Sub


Function Inicializa_UI() As Boolean
On Error GoTo dkfjdkjk

If Not Inicializa_PacotesRecebidos_UI(cChaveAssinante) Then Exit Function

txtNomeAssinante = cNomeAssinante

Inicializa_UI = True

Exit Function
dkfjdkjk:
MsgBox Err.Description

End Function


Function Inicializa_PacotesRecebidos_UI(cChaveAssinante As String) As Boolean
On Error GoTo skdjsk

Set dbgPacotesRecebidos.DataSource = Assinante_ListaPacotes(cChaveAssinante)

Inicializa_PacotesRecebidos_UI = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Sub Form_Activate()
On Error GoTo dskjkj

If Not Inicializa_UI Then Unload Me

Monta_clTiposArquivo

Exit Sub

dskjkj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 16 And Shift = 3 Then
    Debug.Print "pressionou"
    bPressionouTeclaIgnorarExeccao = True
End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 16 Or KeyCode = 17 And bPressionouTeclaIgnorarExeccao Then
    Debug.Print "soltou"
    bPressionouTeclaIgnorarExeccao = False
End If


End Sub
