VERSION 5.00
Begin VB.Form frmEnviarEmail 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Enviar E-Mail"
   ClientHeight    =   8025
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5775
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8025
   ScaleWidth      =   5775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame frameDadosEnvio 
      BackColor       =   &H00E0E0E0&
      Height          =   5820
      Left            =   135
      TabIndex        =   6
      Top             =   2010
      Width           =   5490
      Begin VB.ListBox lsAnexos 
         Height          =   645
         Left            =   60
         TabIndex        =   3
         Top             =   4845
         Width           =   5325
      End
      Begin VB.TextBox txtMensagem 
         Height          =   2235
         Left            =   60
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Top             =   2235
         Width           =   5310
      End
      Begin VB.TextBox txtAssunto 
         Height          =   360
         Left            =   975
         TabIndex        =   1
         Top             =   1395
         Width           =   4395
      End
      Begin VB.TextBox txtPara 
         Height          =   360
         Left            =   975
         TabIndex        =   0
         Top             =   915
         Width           =   4395
      End
      Begin VB.TextBox txtDE 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   975
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   420
         Width           =   4395
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Anexo(s)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   60
         TabIndex        =   13
         Top             =   4515
         Width           =   1260
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Mensagem"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   60
         TabIndex        =   12
         Top             =   1815
         Width           =   1260
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Assunto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   60
         TabIndex        =   11
         Top             =   1395
         Width           =   915
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Para..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   60
         TabIndex        =   10
         Top             =   915
         Width           =   1065
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "De......"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   60
         TabIndex        =   7
         Top             =   420
         Width           =   900
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   1650
      Left            =   120
      TabIndex        =   9
      Top             =   165
      Width           =   5550
      Begin VB.PictureBox Picture1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1605
         Left            =   45
         Picture         =   "frmEnviarEmail.frx":0000
         ScaleHeight     =   1605
         ScaleWidth      =   1605
         TabIndex        =   16
         Top             =   15
         Width           =   1605
      End
      Begin VB.CommandButton cmdAdicionarArquivos 
         BackColor       =   &H00FFFFFF&
         Height          =   840
         Left            =   3105
         Picture         =   "frmEnviarEmail.frx":0807
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   420
         Width           =   1170
      End
      Begin VB.CommandButton cmdEnviar 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   1890
         Picture         =   "frmEnviarEmail.frx":0B50
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   420
         Width           =   1170
      End
      Begin VB.CommandButton cmdFechar 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   4290
         Picture         =   "frmEnviarEmail.frx":106A
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   420
         Width           =   1080
      End
      Begin VB.Label lblMsgEnvio 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "ENVIAR EMAIL"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   1920
         TabIndex        =   17
         Top             =   60
         Width           =   3525
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   8070
      Left            =   0
      TabIndex        =   15
      Top             =   -45
      Width           =   5775
   End
End
Attribute VB_Name = "frmEnviarEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bEnvioAutomatico As Boolean
Private Sub cmdAdicionarArquivos_Click()
On Error GoTo kjksjdks
Dim cArquivo As String

cArquivo = BuscaArquivo(Me, "*.*", CurDir, "SELECIONE O ARQUIVO A SER ANEXADO", "*.*", True)

If Len(Trim(Dir(cArquivo, vbArchive))) > 0 Then
    lsAnexos.AddItem cArquivo
End If


Exit Sub
kjksjdks:
MsgBox Err.Description
Resume Next
End Sub


Function IncluirNoListSemErro(cTexto) As Boolean
On Error GoTo sdjsk
Dim bExiste As Boolean

For i = 1 To lsAnexos.ListCount - 1
    If lsAnexos.List(i) = cTexto Then
        bExiste = True
    End If
Next

If Not bExiste Then
   lsAnexos.AddItem cTexto
End If



Exit Function
sdjsk:
MsgBox Err.Description

End Function

Private Sub cmdEnviar_Click()
On Error GoTo skdjskj
Dim bRet As Boolean

If Len(Trim(txtPara)) = 0 Then
    MsgBox "Não foi informado um email", vbExclamation
Else
    If Not ValidEMail(txtPara) Then
        Exit Sub
    End If
End If

If Len(Trim(txtAssunto)) = 0 Then
    MsgBox "Não foi especificado um assunto", vbExclamation
    Exit Sub
End If
lblMsgEnvio = "ENVIANDO EMAIL...."
'animacao.Visible = True
frameDadosEnvio.Enabled = False
'frameProgresso.Visible = True
cmdFechar.Enabled = False
cmdEnviar.Enabled = False
cmdAdicionarArquivos.Enabled = False
txtMSG = "ENVIANDO EMAIL...." & vbCrLf & vbCrLf & vbCrLf & "DE : " & txtDE & vbCrLf & vbCrLf & "PARA :" & txtPara & vbCrLf & vbCrLf & "ASSUNTO : " & txtAssunto

bRet = Enviar_Cmd()
cmdFechar.Enabled = True
lblMsgEnvio = "ENVIAR EMAIL"
frameDadosEnvio.Enabled = True
cmdAdicionarArquivos.Enabled = True
cmdEnviar.Enabled = True
'animacao.Visible = False
'frameProgresso.Visible = False
'frameDadosEnvio.Visible = True

DoEvents
'If bRet Then
    'frameDadosEnvio.Visible = False
'If SMTP_SemInterface Then
If bEnviar Then
   Unload Me
Else
    If SMTP_SemInterface Then
        Unload Me
    End If
End If
'End If
'End If


Exit Sub
skdjskj:
MsgBox Err.Description & " - cmdEnviar_Click"
End Sub
Function Enviar_Cmd() As Boolean
On Error GoTo skdjskj

Set clArquivosAnexos = New Collection


For i = 0 To lsAnexos.ListCount - 1
    clArquivosAnexos.Add lsAnexos.List(i)
Next

    
Enviar_Cmd = Enviar_Acao(CStr(txtDE), CStr(txtPara), CStr(txtAssunto), CStr(txtMensagem), clArquivosAnexos)

Exit Function
skdjskj:
MsgBox Err.Description & " - Enviar_CMD(" & txtDE & "," & txtPara & "," & txtAssunto & "," & txtMensagem & ")"

End Function
Private Sub cmdFechar_Click()

bEnviar = False

Set clArquivosAnexos = New Collection

Unload Me




End Sub

Private Sub Form_Activate()
On Error GoTo skjdskjdk
frmEnviarEmail.Visible = Not SMTP_SemInterface
If bEnvioAutomatico Then
   cmdEnviar.Visible = False
   frameDadosEnvio.Enabled = False
   cmdAdicionarArquivos.Enabled = False
   '.Visible = True
   Enviar_Cmd
   Unload Me
   Exit Sub
Else
   'animacao.Visible = False
   frameDadosEnvio.Enabled = True
   cmdAdicionarArquivos.Enabled = True
End If

Exit Sub
skjdskjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
    If cmdFechar.Enabled Then
       cmdFechar_Click
    End If
End If
End Sub

Private Sub lsAnexos_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dsdksjk


If KeyCode = vbKeyDelete Then
   If lsAnexos.ListIndex >= 0 Then
      lsAnexos.RemoveItem lsAnexos.ListIndex
   End If
End If


Exit Sub
dsdksjk:
MsgBox Err.Description

End Sub
