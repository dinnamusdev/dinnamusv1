VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmAtualizacao_PastaPadraoLoteArquivos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lote de Arquivos - Pasta Padrão"
   ClientHeight    =   2220
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   4425
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&CANCELAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   2460
      TabIndex        =   3
      Top             =   1470
      Width           =   1485
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   600
      TabIndex        =   1
      Top             =   1485
      Width           =   1485
   End
   Begin MSDataListLib.DataCombo dcPastaPadrao 
      Height          =   315
      Left            =   150
      TabIndex        =   0
      Top             =   660
      Width           =   4080
      _ExtentX        =   7197
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   750
      Left            =   -15
      TabIndex        =   4
      Top             =   1365
      Width           =   4425
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Pasta Padrão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   165
      TabIndex        =   2
      Top             =   315
      Width           =   4080
   End
End
Attribute VB_Name = "frmAtualizacao_PastaPadraoLoteArquivos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public IDAtualizacao As Long
Public cPastaPadrao As String
Private Sub cmdOK_Click()
cPastaPadrao = dcPastaPadrao
Unload Me
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Activate()
cPastaPadrao = ""
If Not IniciarUI() Then Unload Me
End Sub




Function IniciarUI() As Boolean
If Not IniciarDbgPastas Then Exit Function
IniciarUI = True
End Function


Function IniciarDbgPastas() As Boolean
On Error GoTo skdjsk
Dim cSQL As String
cSQL = "select '%PASTA_DINNAMUS%' pasta" & _
" union " & _
"select '%PASTA_SISTEMA_SO%' pasta" & _
" union " & _
"select raiz + '\' + pasta from dinnamus_update_pastas where id_du=" & IDAtualizacao

Set dcPastaPadrao.RowSource = Conexao.Execute(cSQL)
dcPastaPadrao.ListField = "pasta"

IniciarDbgPastas = True
Exit Function
skdjsk:
MsgBox Err.Description
End Function


