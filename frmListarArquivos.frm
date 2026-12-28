VERSION 5.00
Begin VB.Form frmListarArquivos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Procurar Arquivos"
   ClientHeight    =   8730
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9090
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8730
   ScaleWidth      =   9090
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPattern 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   30
      TabIndex        =   13
      Top             =   3945
      Width           =   2745
   End
   Begin VB.CommandButton cmdDesmarcar 
      Caption         =   "&Desmarcar TODOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4710
      TabIndex        =   11
      Top             =   4425
      Width           =   1890
   End
   Begin VB.CommandButton cmdMarcarTodos 
      Caption         =   "Marcar &TODOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2820
      TabIndex        =   10
      Top             =   4425
      Width           =   1890
   End
   Begin VB.CommandButton cmdEscolher 
      Caption         =   "&Adicionar Selecionados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6600
      TabIndex        =   7
      Top             =   4425
      Width           =   2430
   End
   Begin VB.Frame Frame2 
      Height          =   780
      Left            =   30
      TabIndex        =   4
      Top             =   7920
      Width           =   9015
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   6735
         TabIndex        =   6
         Top             =   195
         Width           =   2040
      End
      Begin VB.CommandButton cmdSelecionar 
         Caption         =   "Selecionar Arquivo(s)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   465
         TabIndex        =   5
         Top             =   180
         Width           =   2040
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Arquivos Selecionados"
      Height          =   3210
      Left            =   0
      TabIndex        =   3
      Top             =   4710
      Width           =   9045
      Begin VB.CommandButton cmdRemoverTudo 
         Caption         =   "R&em.Tudo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   7875
         TabIndex        =   12
         Top             =   1920
         Width           =   1080
      End
      Begin VB.ListBox lsSelecionados 
         Height          =   2790
         ItemData        =   "frmListarArquivos.frx":0000
         Left            =   75
         List            =   "frmListarArquivos.frx":0002
         TabIndex        =   9
         Top             =   225
         Width           =   7740
      End
      Begin VB.CommandButton cmdRemover 
         Caption         =   "&Remover"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   7875
         TabIndex        =   8
         Top             =   1305
         Width           =   1080
      End
   End
   Begin VB.FileListBox File1 
      Height          =   4380
      Left            =   2775
      MultiSelect     =   2  'Extended
      TabIndex        =   2
      Top             =   0
      Width           =   6255
   End
   Begin VB.DriveListBox Drive1 
      Height          =   315
      Left            =   30
      TabIndex        =   1
      Top             =   4410
      Width           =   2730
   End
   Begin VB.DirListBox Dir1 
      Height          =   3915
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   2760
   End
End
Attribute VB_Name = "frmListarArquivos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bSelecaoSimples As Boolean
Public clLista As New Collection
Public cTipoArquivo As String

Private Sub cmdDesmarcar_Click()
On Error GoTo dkjsdkj


For i = 0 To File1.ListCount - 1
    File1.Selected(i) = False
Next


Exit Sub
dkjsdkj:
MsgBox Err.Description

End Sub

Private Sub cmdEscolher_Click()
On Error GoTo skdjsdkj



For i = 0 To File1.ListCount - 1
    If File1.Selected(i) = True Then
       IncluirNoListSemErro File1.Path & "\" & File1.List(i), File1.List(i)
    End If
Next


Exit Sub
skdjsdkj:
MsgBox Err.Description
End Sub
Function IncluirNoListSemErro(cTexto, cKey) As Boolean
On Error GoTo sdjsk
Dim bExiste As Boolean
For i = 1 To lsSelecionados.ListCount - 1
    If lsSelecionados.List(i) = cTexto Then
        bExiste = True
    End If
Next


If Not bExiste Then
   If bSelecaoSimples And lsSelecionados.ListCount = 1 Then
      Exit Function
   End If
   lsSelecionados.AddItem cTexto
End If



Exit Function
sdjsk:
MsgBox Err.Description
End Function
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdMarcarTodos_Click()
On Error GoTo dkjsdkj


For i = 0 To File1.ListCount - 1
    File1.Selected(i) = True
Next


Exit Sub
dkjsdkj:
MsgBox Err.Description
End Sub

Private Sub cmdRemover_Click()
On Error GoTo skdjsk

If lsSelecionados.ListCount > 0 And lsSelecionados.ListIndex > -1 Then
    If lsSelecionados.Selected(lsSelecionados.ListIndex) Then
        lsSelecionados.RemoveItem (lsSelecionados.ListIndex)
        If lsSelecionados.ListCount > 0 Then
            lsSelecionados.Selected(0) = True
        End If
    End If
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdRemoverTudo_Click()
On Error GoTo dkjsdkj


For i = lsSelecionados.ListCount - 1 To 0 Step -1
    
    lsSelecionados.RemoveItem (i)
    
Next


Exit Sub
dkjsdkj:
MsgBox Err.Description
End Sub

Private Sub cmdSelecionar_Click()
On Error GoTo sdjsk


For i = 0 To lsSelecionados.ListCount - 1
    clLista.Add lsSelecionados.List(i)
Next

If clLista.count > 0 Then

    Set clArquivosSelecionadosMod = clLista
    
    Unload Me
Else
    MsgBox "Nenhum arquivo selecionado", vbExclamation
End If


Exit Sub
sdjsk:
MsgBox Err.Description

End Sub

Private Sub Dir1_Change()
On Error GoTo sdjsk

File1.Path = Dir1.Path

Exit Sub
sdjsk:
MsgBox Err.Description



End Sub

Private Sub Drive1_Change()
On Error GoTo skdjsk
Dir1.Path = Drive1
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
File1.Pattern = cTipoArquivo
txtPattern = cTipoArquivo
End Sub

Private Sub Form_Load()
If Len(Trim(cTipoArquivo)) = 0 Then
cTipoArquivo = "*.xml"
End If
End Sub


Private Sub txtPattern_KeyPress(KeyAscii As Integer)
On Error GoTo kjdskdjsk
If KeyAscii = 13 Then
    File1.Pattern = txtPattern
End If
Exit Sub
kjdskdjsk:
MsgBox Err.Description
End Sub
