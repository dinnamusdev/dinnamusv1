VERSION 5.00
Begin VB.Form frmUpdateConfirmar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DinnamuS Update 1.0"
   ClientHeight    =   5715
   ClientLeft      =   45
   ClientTop       =   735
   ClientWidth     =   10695
   Icon            =   "frmUpdateConfirmar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   10695
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAtualizar 
      Caption         =   "&Atualizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   8940
      Picture         =   "frmUpdateConfirmar.frx":1082
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4800
      Width           =   1530
   End
   Begin VB.Frame Frame1 
      Caption         =   "Informações da Atualização"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4650
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10500
      Begin VB.TextBox txtInfo 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4125
         Left            =   180
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   360
         Width           =   10170
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Height          =   855
      Left            =   60
      TabIndex        =   3
      Top             =   4755
      Width           =   10500
   End
   Begin VB.Menu config 
      Caption         =   "Config"
      Index           =   1
      Begin VB.Menu serv 
         Caption         =   "Servidor"
         Index           =   2
      End
      Begin VB.Menu so 
         Caption         =   "Sistema  Operacional"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmUpdateConfirmar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Ok As Boolean

Private Sub cfg_Click()

End Sub

Private Sub cmdAtualizar_Click()
If MsgBox("DESEJA REALIZAR ESTA ATUALIZAÇÃO ?", vbQuestion + vbYesNo) = vbYes Then
    Ok = True
    Unload Me
End If
End Sub

Private Sub Form_Activate()
    Ok = False
    If Not IniciarUI Then
        MsgBox "Não foi possível carregar o blv", vbExclamation, "INICIAR ATUALIZAÇÃO"
        Unload Me
    End If
End Sub

Function IniciarUI() As Boolean
On Error GoTo ffdkjfk

txtInfo = CarregarBLV()

IniciarUI = True

Exit Function
ffdkjfk:
MsgBox Err.Description
End Function

Private Sub serv_Click(Index As Integer)
    frmUpdateCFG.CarregarConfig = True
    frmUpdateCFG.Show 1
    
    'If frmUpdateCFG.Ok Then
    '   If Not IniciarConexao() Then
    '      MsgBox "NÃO FOI POSSIVEL COMUNICAR COM O SERVIDOR", vbExclamation, "INICIANDO UPDATE"
    '      Exit Sub
    '   End If
    'End If
    
End Sub

Private Sub so_Click(Index As Integer)
frmSistemaOperacional.Show 1
End Sub
