VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmAtualizacao_Novo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Criar Atualização"
   ClientHeight    =   7620
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7695
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   7695
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdGravar 
      Caption         =   "Gravar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   1440
      TabIndex        =   3
      Top             =   6645
      Width           =   1590
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   4920
      TabIndex        =   4
      Top             =   6645
      Width           =   1590
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados Atualização"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6285
      Left            =   165
      TabIndex        =   5
      Top             =   180
      Width           =   7425
      Begin VB.TextBox txtVersao 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3300
         TabIndex        =   12
         Top             =   540
         Width           =   2205
      End
      Begin VB.TextBox txtDescritivo 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4755
         Left            =   210
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Top             =   1320
         Width           =   7065
      End
      Begin MSMask.MaskEdBox mskData 
         Height          =   375
         Left            =   5520
         TabIndex        =   1
         Top             =   540
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   661
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtNome 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   210
         TabIndex        =   0
         Top             =   555
         Width           =   3060
      End
      Begin VB.Label Label5 
         Caption         =   "VERSAO"
         Height          =   300
         Left            =   3330
         TabIndex        =   11
         Top             =   315
         Width           =   1530
      End
      Begin VB.Label Label6 
         Caption         =   "DESCRITIVO"
         Height          =   300
         Left            =   195
         TabIndex        =   10
         Top             =   975
         Width           =   1530
      End
      Begin VB.Label Label4 
         Caption         =   "DATA"
         Height          =   300
         Left            =   5565
         TabIndex        =   9
         Top             =   300
         Width           =   1530
      End
      Begin VB.Label Label3 
         Caption         =   "NOME"
         Height          =   300
         Left            =   210
         TabIndex        =   8
         Top             =   345
         Width           =   1530
      End
      Begin VB.Label Label2 
         Height          =   315
         Left            =   210
         TabIndex        =   7
         Top             =   435
         Width           =   1320
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   900
      Left            =   150
      TabIndex        =   6
      Top             =   6540
      Width           =   7455
   End
End
Attribute VB_Name = "frmAtualizacao_Novo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public IdConsultas As Long
Private rstTmp As New ADODB.Recordset
'Public bIncluir As Boolean
'
Private Sub cmdCancelar_Click()
rstTmp.CancelUpdate
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo skdjsk
If MsgBox("CONFIRMA A GRAVAÇÃO DA ATUALIZAÇÃO", vbQuestion + vbYesNo) = vbYes Then
    If GravarAtualizacao(txtNome, mskData, txtDescritivo, txtVersao) Then
        MsgBox "ATUALIZAÇÃO CRIADA COM SUCESSO", vbInformation
        Unload Me
    Else
        MsgBox "NÃO FOI POSSÍVEL CRIA A ATUALIZAÇÃO", vbExclamation
    End If
End If
Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdLocalizarDescritivo_Click()
On Error GoTo dsdsd
Dim cArquivo As String

cArquivo = BuscaArquivo(Me, "*.TXT", CFG_PastaDeTrabalho, "SELECIONE O DESCRITIVO DESTA ATUALIZAÇÃO", "*.TXT", False)
If Trim(Dir(cArquivo, vbArchive)) <> "" Then
    txtDescritivo = cArquivo
End If
Exit Sub
dsdsd:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskj

'If bIncluir Then
    IniciarUI
'End If



Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
    
End Sub

Private Sub mskData_GotFocus()
mskData.Mask = "99/99/99"
End Sub

Private Sub mskData_LostFocus()
mskData.Mask = ""
End Sub


Function IniciarUI() As Boolean
On Error GoTo skdjskj
Set rstTmp = New ADODB.Recordset
If IdConsultas = 0 Then
   NovaAtualizacao
   txtNome = "1.1-DTI-" & Format(date, "DDMMYY")
   mskData = date
   txtVersao = "1.1"
Else
  ConsultarAtualizacao IdConsultas
  txtNome = rstTmp.Fields("nome").Value
  txtVersao = IIf(IsNull(rstTmp.Fields("versao").Value), "", rstTmp.Fields("versao").Value)
  mskData = rstTmp.Fields("data").Value
  If rstTmp.Fields("descritivo").ActualSize > 0 Then
      Dim cNomeArquivo As String
      cNomeArquivo = CFG_PastaDeTrabalho & "\descritivo" & rstTmp.Fields("id").Value & ".txt"
    
      BlobToFile rstTmp.Fields("descritivo"), cNomeArquivo
      txtDescritivo = LerArquivo_FSO(cNomeArquivo)
      Kill cNomeArquivo
  End If
  
End If
IniciarUI = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function CarregarDescritivo() As Boolean
On Error GoTo dkfjdk


If Not bIncluir Then
  'BlobToFile
  
End If


CarregarDescritivo = True


Exit Function
dkfjdk:
MsgBox Err.Description
End Function
Function CarregarAtualizacao() As Boolean
'On Error GoTo skjskdjs
'Dim Ret As Boolean


End Function

Function NovaAtualizacao() As Boolean
On Error GoTo skjskdjs
Dim Ret As Boolean


rstTmp.Open "select * from dinnamus_update_dados where id=0", Conexao, adOpenStatic, adLockOptimistic
rstTmp.AddNew

NovaAtualizacao = True

Exit Function
skjskdjs:
MsgBox Err.Description

End Function
Function ConsultarAtualizacao(ID As Long) As Boolean
On Error GoTo skjskdjs
Dim Ret As Boolean


rstTmp.Open "select * from dinnamus_update_dados where id=" & ID, Conexao, adOpenStatic, adLockOptimistic
'rstTmp.AddNew

ConsultarAtualizacao = True

Exit Function
skjskdjs:
MsgBox Err.Description

End Function


Function GravarAtualizacao(Nome As String, Data As Date, Descritivo As String, Versao As String) As Boolean
On Error GoTo skjskdjs
Dim Ret As Boolean


'rstTmp.Open "select * from dinnamus_update_dados where id=0", Conexao, adOpenStatic, adLockOptimistic
'rstTmp.AddNew
rstTmp.Fields("nome").Value = Nome
rstTmp.Fields("data").Value = Data
rstTmp.Fields("versao").Value = Versao
rstTmp.UpdateBatch adAffectCurrent

If Len(Trim(Descritivo)) > 0 Then
    Dim Arquivo As TextStream
    
    Dim NomeArquivo As String
    
    NomeArquivo = CFG_PastaDeTrabalho & "\descritivo_" & rstTmp.Fields("id").Value & ".txt"
    
    Set Arquivo = CriarArquivo_FSO(NomeArquivo)
    Arquivo.Write Descritivo
    Arquivo.Close
    
    FileToBlob rstTmp.Fields("descritivo"), NomeArquivo
    
    Kill NomeArquivo
    
End If
rstTmp.UpdateBatch adAffectCurrent

GravarAtualizacao = True

Exit Function
skjskdjs:
MsgBox Err.Description

End Function


Private Sub txtDescritivo_GotFocus()
KeyPreview = False
End Sub

Private Sub txtDescritivo_LostFocus()
KeyPreview = True
End Sub
