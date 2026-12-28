VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form BaixaLote 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Data do Pagamento"
   ClientHeight    =   2460
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4440
   Icon            =   "BaixaLote.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2460
   ScaleWidth      =   4440
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   2520
      Picture         =   "BaixaLote.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1515
      Width           =   1095
   End
   Begin VB.CommandButton command1 
      Caption         =   "&Confirmar"
      Height          =   765
      Left            =   720
      Picture         =   "BaixaLote.frx":28FC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1515
      Width           =   1095
   End
   Begin MSMask.MaskEdBox datapg 
      Height          =   330
      Left            =   2595
      TabIndex        =   1
      Top             =   900
      Width           =   1380
      _ExtentX        =   2434
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.Label Label5 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   900
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   4140
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00DDECEE&
      Caption         =   "Esta operação efetuara a baixa de todas a duplicatas selecionadas para a data abaixo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4155
   End
   Begin VB.Label Label1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Data do Pagamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   420
      TabIndex        =   0
      Top             =   930
      Width           =   2085
   End
End
Attribute VB_Name = "BaixaLote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo dkjdkjf
aPagar.DTPGLOTE = datapg
Unload Me
Exit Sub
dkjdkjf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo ksjdfkjk
aPagar.DTPGLOTE = ""
Unload Me
Exit Sub
ksjdfkjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskdj
datapg = Date
datapg.Mask = "99/99/99"
datapg.SetFocus
datapg.SelStart = 0
datapg.SelLength = 8
Exit Sub
skdjskdj:
MsgBox Err.Description
 Resume Next
End Sub
