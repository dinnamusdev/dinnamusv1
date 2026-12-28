VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmPrincipal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Dinnamus 1.0 - Gerador de Trigger"
   ClientHeight    =   8250
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5850
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8250
   ScaleWidth      =   5850
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frmConectarServidor 
      Caption         =   "Informações do Servidor Atual"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8130
      Left            =   60
      TabIndex        =   0
      Top             =   75
      Width           =   5580
      Begin VB.ComboBox cbBancos 
         Height          =   315
         Left            =   840
         TabIndex        =   15
         Top             =   330
         Width           =   2400
      End
      Begin VB.CommandButton cmdConsultarTab 
         Caption         =   "Consultar Tabelas"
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
         Left            =   3285
         TabIndex        =   4
         Top             =   330
         Width           =   2070
      End
      Begin VB.Frame frmTabelas 
         Caption         =   "Tabelas Disponíveis"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7215
         Left            =   150
         TabIndex        =   2
         Top             =   735
         Width           =   5280
         Begin VB.Frame frmProgresso 
            Caption         =   "Progresso da Ação"
            Height          =   690
            Left            =   120
            TabIndex        =   11
            Top             =   6360
            Width           =   5055
            Begin MSComctlLib.ProgressBar pbProgressoAcao 
               Height          =   375
               Left            =   120
               TabIndex        =   12
               Top             =   225
               Width           =   4830
               _ExtentX        =   8520
               _ExtentY        =   661
               _Version        =   393216
               Appearance      =   1
               Scrolling       =   1
            End
         End
         Begin VB.CommandButton cmdSelecionarTudo 
            Caption         =   "Selecionar Tudo"
            Height          =   255
            Left            =   135
            TabIndex        =   10
            Top             =   255
            Width           =   1620
         End
         Begin VB.Frame frmOpcoesDeGatilho 
            Caption         =   "Opções de Gatilho"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1080
            Left            =   150
            TabIndex        =   6
            Top             =   5235
            Width           =   3450
            Begin VB.OptionButton Option1 
               Caption         =   "Remover Gatilho"
               Height          =   270
               Left            =   1395
               TabIndex        =   14
               Top             =   705
               Width           =   1620
            End
            Begin VB.OptionButton opCriarTrigger 
               Caption         =   "Cria Gatilho"
               Height          =   270
               Left            =   120
               TabIndex        =   13
               Top             =   705
               Value           =   -1  'True
               Width           =   1620
            End
            Begin VB.CheckBox chkDelete 
               Caption         =   "Delete"
               Height          =   285
               Left            =   2310
               TabIndex        =   9
               Top             =   330
               Width           =   855
            End
            Begin VB.CheckBox chkUpdate 
               Caption         =   "Update"
               Height          =   285
               Left            =   1155
               TabIndex        =   8
               Top             =   330
               Width           =   930
            End
            Begin VB.CheckBox chkInsert 
               Caption         =   "Insert"
               Height          =   285
               Left            =   105
               TabIndex        =   7
               Top             =   330
               Width           =   1320
            End
         End
         Begin VB.CommandButton cmdGerarTrigger 
            Caption         =   "Executar"
            Enabled         =   0   'False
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
            Left            =   3615
            TabIndex        =   5
            Top             =   5340
            Width           =   1545
         End
         Begin VB.ListBox lstListaTabelas 
            Height          =   4560
            ItemData        =   "Principal.frx":0000
            Left            =   120
            List            =   "Principal.frx":0002
            Style           =   1  'Checkbox
            TabIndex        =   3
            Top             =   510
            Width           =   5010
         End
      End
      Begin VB.Label Label3 
         Caption         =   "Banco"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   225
         TabIndex        =   1
         Top             =   345
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Function MontarListaBancos() As Boolean
On Error GoTo dfjdkj

Dim bRetorno As Boolean
Dim clListaBancos As Collection

Set clListaBancos = ListarBancos_Servidor

If clListaBancos.Count > 0 Then
    bRetorno = True
    For i = 1 To clListaBancos.Count
        cbBancos.AddItem clListaBancos(i)
    Next
End If

Exit Function
dfjdkj:
MsgBox Err.Description

End Function

 

Private Sub cmdConsultarTab_Click()
On Error GoTo ksjdksjk

If Len(Trim(cbBancos)) > 0 Then
   Dim clTabelas As Collection
   Set clTabelas = ListarTabelas(cbBancos)
   lstListaTabelas.Clear
   If clTabelas.Count > 0 Then
      For i = 1 To clTabelas.Count
          lstListaTabelas.AddItem clTabelas(i)
      Next
      LiberarControles True
   Else
      LiberarControles False
   End If
   cmdSelecionarTudo.Caption = "Selecionar Tudo"
Else
    MsgBox "Selecione um banco !!!!", vbInformation
End If

Exit Sub
ksjdksjk:
MsgBox Err.Description

End Sub

Private Sub cmdGerarTrigger_Click()
On Error GoTo kdjskdjs
If chkInsert.Value = 0 And chkUpdate.Value = 0 And chkDelete.Value = 0 Then
   MsgBox "Selecione um dos gatilhos para inciar processo", vbInformation
Else
    Dim clTabelasSelecionadas As New Collection
    For i = 0 To lstListaTabelas.ListCount - 1
        If lstListaTabelas.Selected(i) Then
           clTabelasSelecionadas.Add lstListaTabelas.List(i)
        End If
    Next
    If clTabelasSelecionadas.Count > 0 Then
       dDaoDinnamus.IniciarTransacao
       If GerarTrigger(cbBancos, clTabelasSelecionadas, IIf(chkInsert.Value = 1, True, False), IIf(chkUpdate.Value = 1, True, False), IIf(chkDelete.Value = 1, True, False), opCriarTrigger.Value, cNomeRepositorio) Then
          dDaoDinnamus.ConfirmarTransacao
          MsgBox "Gatilho(s) " & IIf(opCriarTrigger.Value, "Criados", "Removidos") & " com sucesso!!!", vbInformation
       Else
          dDaoDinnamus.DesfazerTransacao
          MsgBox cMensagemErro, vbInformation
       End If
    Else
        MsgBox "Não foi selecionado nenhuma tabela", vbInformation
    End If
End If

Exit Sub
kdjskdjs:
MsgBox Err.Description
End Sub

Private Sub cmdSelecionarTudo_Click()
On Error GoTo skdjskj

For i = 0 To lstListaTabelas.ListCount - 1
    lstListaTabelas.Selected(i) = IIf(cmdSelecionarTudo.Caption = "Selecionar Tudo", True, False)
Next

If cmdSelecionarTudo.Caption = "Selecionar Tudo" Then
   cmdSelecionarTudo.Caption = "Remover Seleção"
Else
   cmdSelecionarTudo.Caption = "Selecionar Tudo"
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo kfjdjfkd


        ChDir App.Path
        
        ChDrive App.Path
        
        If Not InicializarConexao() Then
           MsgBox "Não foi possivel conectar o servidor de produção.", vbExclamation
           End
        End If
           
        
        lstListaTabelas.Enabled = MontarListaBancos()
        
        
        
Exit Sub
kfjdjfkd:
MsgBox Err.Description
End Sub
Function ObtemNomeBanco()
On Error GoTo kjskdjk
Dim vrDados As Variant
vrDados = Split(dDaoDinnamus.ObjetoConexao, ";")
For i = 0 To UBound(vrDados) - 1
    If vrDados(i) Like "Initial Catalog*" Then
       ObtemNomeBanco = Mid(vrDados(i), InStr(vrDados(i), "=") + 1, 30)
       Exit For
    End If
Next

Exit Function
kjskdjk:
MsgBox Err.Description
End Function
Sub LiberarControles(bSituacao As Boolean)
    frmTabelas.Enabled = bSituacao
    lstListaTabelas.Enabled = bSituacao
    frmOpcoesDeGatilho.Enabled = bSituacao
    chkDelete.Enabled = bSituacao
    chkInsert.Enabled = bSituacao
    chkUpdate.Enabled = bSituacao
    cmdGerarTrigger.Enabled = bSituacao
End Sub
Public Sub InicializaProgressBar(nValorTotal As Integer)
On Error GoTo dfjdkj

pbProgressoAcao.Min = 0
pbProgressoAcao.Max = nValorTotal

Exit Sub
dfjdkj:
MsgBox Err.Description
End Sub
Public Sub AtualizaProgressBarra(nContador As Integer)
On Error GoTo ksjdksj


pbProgressoAcao.Value = nContador

Exit Sub
ksjdksj:
MsgBox Err.Description
End Sub

