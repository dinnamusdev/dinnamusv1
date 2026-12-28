VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmAtualizacao_Arquivo_Obrigatorio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Arquivo Obrigatorio da Atualização"
   ClientHeight    =   5700
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7755
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5700
   ScaleWidth      =   7755
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   645
      Left            =   4875
      TabIndex        =   2
      Top             =   4785
      Width           =   1590
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "Gravar"
      Height          =   645
      Left            =   1395
      TabIndex        =   1
      Top             =   4785
      Width           =   1590
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados do Arquivo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4455
      Left            =   120
      TabIndex        =   0
      Top             =   30
      Width           =   7455
      Begin VB.CheckBox chkEstacao 
         Caption         =   "Estação"
         Height          =   510
         Left            =   5850
         TabIndex        =   16
         Top             =   3390
         Width           =   1260
      End
      Begin VB.CheckBox chkServidor 
         Caption         =   "Servidor"
         Height          =   510
         Left            =   4020
         TabIndex        =   15
         Top             =   3420
         Width           =   1260
      End
      Begin VB.ComboBox cbAcaoPosProc 
         Height          =   315
         ItemData        =   "frmAtualizacao_Arquivo_obrigatorios.frx":0000
         Left            =   225
         List            =   "frmAtualizacao_Arquivo_obrigatorios.frx":0010
         TabIndex        =   13
         Top             =   3540
         Width           =   3540
      End
      Begin MSDataListLib.DataCombo cbPasta 
         Height          =   315
         Left            =   3750
         TabIndex        =   12
         Top             =   2670
         Width           =   3600
         _ExtentX        =   6350
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.ComboBox cbProcedimentoAtualizacao 
         Height          =   315
         ItemData        =   "frmAtualizacao_Arquivo_obrigatorios.frx":004A
         Left            =   210
         List            =   "frmAtualizacao_Arquivo_obrigatorios.frx":0054
         TabIndex        =   10
         Top             =   2670
         Width           =   3540
      End
      Begin VB.TextBox txtCRC 
         Height          =   390
         Left            =   210
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   1635
         Width           =   3285
      End
      Begin VB.CommandButton cmdLocalizarArquivo 
         Caption         =   "..."
         Height          =   390
         Left            =   6885
         TabIndex        =   6
         Top             =   795
         Width           =   480
      End
      Begin VB.TextBox txtNome 
         Height          =   390
         Left            =   210
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   795
         Width           =   6660
      End
      Begin VB.Label Label6 
         Caption         =   "ACAO POS-PROCEDIMENTO"
         Height          =   285
         Left            =   210
         TabIndex        =   14
         Top             =   3195
         Width           =   3450
      End
      Begin VB.Label Label5 
         Caption         =   "PASTA  DE ATUALIZAÇÃO"
         Height          =   285
         Left            =   3795
         TabIndex        =   11
         Top             =   2310
         Width           =   3435
      End
      Begin VB.Label Label4 
         Caption         =   "PROCEDIMENTO"
         Height          =   285
         Left            =   195
         TabIndex        =   9
         Top             =   2325
         Width           =   3645
      End
      Begin VB.Label Label3 
         Caption         =   "CRC"
         Height          =   285
         Left            =   210
         TabIndex        =   7
         Top             =   1335
         Width           =   1530
      End
      Begin VB.Label Label2 
         Caption         =   "NOME"
         Height          =   285
         Left            =   240
         TabIndex        =   4
         Top             =   495
         Width           =   1530
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   900
      Left            =   105
      TabIndex        =   3
      Top             =   4680
      Width           =   7455
   End
End
Attribute VB_Name = "frmAtualizacao_Arquivo_Obrigatorio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public IDAtualizacao As Long
Public idArquivo As Long
Private bFormActive As Boolean
Dim rstTmp As New ADODB.Recordset

Private Sub cmdCancelar_Click()
rstTmp.CancelBatch adAffectAllChapters
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo skdskjk
If Len(Trim(txtNome)) = 0 Then
    MsgBox "É PRECISO INFORMA O ARQUIVO", vbExclamation
    Exit Sub
End If
If MsgBox("CONFIRMA A GRAVAÇÃO DO ARQUIVO NA ATUALIZAÇÃO ?", vbQuestion + vbYesNo) = vbYes Then
    If GravarArquivo() Then
        MsgBox "ARQUIVO GRAVADO COM SUCESSO", vbInformation
        If idArquivo > 0 Then
            Unload Me
        Else
            LimpaCampos
            IniciarUI
        End If
    Else
        MsgBox "NÃO FOI POSSÍVEL GRAVAR O ARQUIVO", vbExclamation
    End If
End If
Exit Sub
skdskjk:
MsgBox Err.Description

End Sub
Sub LimpaCampos()
txtNome = ""
txtCRC = ""
cbProcedimentoAtualizacao = ""
'chkAtivo.Value = 0
chkServidor.Value = 0
chkEstacao.Value = 0

End Sub
Function GravarArquivo() As Boolean
On Error GoTo skdskjk
Dim clArquivo As New Collection
Dim cNomeArquizoZIP As String

clArquivo.Add txtNome

cNomeArquizoZIP = Left(txtNome, Len(Trim(txtNome)) - 3) & "zip"

If ZipArquivo(clArquivo, cNomeArquizoZIP) Then
    rstTmp.Fields("nomearquivo").Value = txtNome
    'rstTmp.Fields("status").Value = chkAtivo.Value
    rstTmp.Fields("crc").Value = txtCRC
    rstTmp.Fields("proc_atualizar").Value = cbProcedimentoAtualizacao
    rstTmp.Fields("proc_atualizar_pasta").Value = cbPasta
    rstTmp.Fields("acao_pos_proc").Value = cbAcaoPosProc
    rstTmp.Fields("servidor").Value = chkServidor.Value
    rstTmp.Fields("estacao").Value = chkEstacao.Value
    
    FileToBlob rstTmp.Fields("arquivo"), cNomeArquizoZIP
    
    Kill cNomeArquizoZIP
    
    rstTmp.UpdateBatch adAffectAllChapters
    
    GravarArquivo = True
End If

Exit Function
skdskjk:
MsgBox Err.Description

End Function
Private Sub cmdLocalizarArquivo_Click()
On Error GoTo sdhskh

Dim Arquivo As String

Arquivo = BuscaArquivo(Me, "*.*", CFG_PastaDeTrabalho, "SELECIONE O ARQUIVO", "*.*", False)
If Len(Trim(Arquivo)) > 0 Then
    Dim rstTmp As New ADODB.Recordset
    'Set rstTmp = Atualizacoes_Arquivo_Listar(IdAtualizacao, Arquivo)
    'If rstTmp.RecordCount >= 0 Then
        If Trim(Dir(Arquivo, vbArchive)) <> "" Then
           txtCRC = CalcularCRC(Arquivo)
           txtNome = Arquivo
        End If
    'Else
    '    MsgBox "O ARQUIVO JÁ FAZ PARTE DESTA ATUALIZAÇÃO", vbInformation
    'End If
End If
Exit Sub
sdhskh:
MsgBox Err.Description
End Sub


Function IniciarUI() As Boolean
On Error GoTo skdjsk

If Not IniciarDbgPastas Then Unload Me

Set rstTmp = New ADODB.Recordset

rstTmp.Open "select * from dinnamus_cfg_update_itens where id=" & idArquivo, Conexao, adOpenStatic, adLockOptimistic

If idArquivo = 0 Then
    rstTmp.AddNew
    'rstTmp.Fields("id_du").Value = IDAtualizacao
End If

If idArquivo > 0 Then
    txtNome = rstTmp.Fields("nomearquivo").Value
    txtCRC = rstTmp.Fields("crc").Value
    cbProcedimentoAtualizacao = rstTmp.Fields("proc_atualizar").Value
    'chkAtivo.Value = IIf(rstTmp.Fields("status").Value, 1, 0)
    cbPasta = rstTmp.Fields("proc_atualizar_pasta").Value
    cbAcaoPosProc = rstTmp.Fields("acao_pos_proc").Value
    
    chkServidor.Value = IIf(rstTmp.Fields("servidor").Value, 1, 0)
    chkEstacao.Value = IIf(rstTmp.Fields("estacao").Value, 1, 0)
    
End If




IniciarUI = True
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Sub Form_Activate()
If Not bFormActive Then
  If Not IniciarUI Then Unload Me
End If
End Sub


Function IniciarDbgPastas() As Boolean
On Error GoTo skdjsk
Dim cSQL As String
cSQL = "select '<<NENHUM>>' pasta " & _
" union " & _
"select '%PASTA_DINNAMUS%' pasta" & _
" union " & _
"select '%PASTA_SISTEMA_SO%' pasta" & _
" union " & _
"select raiz + '\' + pasta from dinnamus_cfg_update_pastas"

Set cbPasta.RowSource = Conexao.Execute(cSQL)
cbPasta.ListField = "pasta"

IniciarDbgPastas = True
Exit Function
skdjsk:
MsgBox Err.Description
End Function
