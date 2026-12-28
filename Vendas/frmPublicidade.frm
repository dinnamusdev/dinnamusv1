VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmPublicidade 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Publicidade PDV"
   ClientHeight    =   8700
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8670
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8700
   ScaleWidth      =   8670
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   1035
      Left            =   105
      TabIndex        =   11
      Top             =   7575
      Width           =   8460
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   7185
         Picture         =   "frmPublicidade.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   3870
         Picture         =   "frmPublicidade.frx":0C02
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   195
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Novo - F2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   510
         Picture         =   "frmPublicidade.frx":1676
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   195
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   855
         Left            =   45
         TabIndex        =   12
         Top             =   135
         Width           =   8355
      End
   End
   Begin VB.Frame FrameImagem 
      Caption         =   "Dados da Imagem"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3030
      Left            =   90
      TabIndex        =   10
      Top             =   4395
      Width           =   8490
      Begin VB.TextBox txtTempoVisivel 
         DataField       =   "TempoVisivel"
         Height          =   450
         Left            =   5010
         TabIndex        =   4
         Top             =   1920
         Width           =   1050
      End
      Begin VB.TextBox txtId 
         DataField       =   "id"
         Height          =   285
         Left            =   6585
         TabIndex        =   16
         Top             =   405
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.CheckBox chkVisivel 
         Caption         =   "Imagem Visível?"
         DataField       =   "ativo"
         Height          =   390
         Left            =   6480
         TabIndex        =   5
         Top             =   2010
         Width           =   1905
      End
      Begin VB.TextBox txtOrdem 
         DataField       =   "ordem"
         Height          =   450
         Left            =   3390
         TabIndex        =   3
         Top             =   1935
         Width           =   1050
      End
      Begin VB.CommandButton cmdImportarImagem 
         Caption         =   "..."
         Height          =   330
         Left            =   2490
         TabIndex        =   1
         Top             =   525
         Width           =   615
      End
      Begin VB.TextBox txtDescricao 
         DataField       =   "descricao"
         Height          =   375
         Left            =   3375
         TabIndex        =   2
         Top             =   885
         Width           =   5040
      End
      Begin VB.Label Label4 
         Caption         =   "Tempo de Exibição(Segundo)"
         Height          =   345
         Left            =   4995
         TabIndex        =   17
         Top             =   1515
         Width           =   2430
      End
      Begin VB.Label Label3 
         Caption         =   "Ordem de Exibição"
         Height          =   345
         Left            =   3375
         TabIndex        =   15
         Top             =   1530
         Width           =   2430
      End
      Begin VB.Label Label2 
         Caption         =   "Descrição da Imagem"
         Height          =   345
         Left            =   3405
         TabIndex        =   14
         Top             =   480
         Width           =   2430
      End
      Begin VB.Image imgPublicidade 
         BorderStyle     =   1  'Fixed Single
         DataField       =   "imagem"
         Height          =   1785
         Left            =   345
         Stretch         =   -1  'True
         Top             =   885
         Width           =   2745
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Imagem"
         Height          =   285
         Left            =   360
         TabIndex        =   13
         Top             =   525
         Width           =   2145
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Listagem de Imagens"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4110
      Left            =   45
      TabIndex        =   0
      Top             =   135
      Width           =   8535
      Begin MSDataGridLib.DataGrid dbgImagens 
         Height          =   3465
         Left            =   165
         TabIndex        =   9
         Top             =   330
         Width           =   8220
         _ExtentX        =   14499
         _ExtentY        =   6112
         _Version        =   393216
         AllowUpdate     =   0   'False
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "descricao"
            Caption         =   "Descrição"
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
            DataField       =   "ordem"
            Caption         =   "Ordem"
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
         BeginProperty Column02 
            DataField       =   "ativo"
            Caption         =   "Visível"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "Sim"
               FalseValue      =   "Não"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   5760
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   780,095
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1065,26
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmPublicidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDaoPublicidade As New DAO_DinnamuS.conexao
Private bFormActive As Boolean
Private rstPublicidade As New ADODB.Recordset

Private Sub cmdAdd_Click()
On Error GoTo dsjkdjsk

If cmdAdd.Caption = "&Novo - F2" Then
   rstPublicidade.AddNew
   rstPublicidade.Fields("ID").Value = dDaoPublicidade.GerarNovoCodigoTabela(dDaoPublicidade.GetObjetoConexao, "OFF_PUBLICIDADE")
   rstPublicidade.Fields("ATIVO").Value = False
   rstPublicidade.Fields("TEMPOVISIVEL").Value = 5
   cmdAdd.Caption = "&Cancelar"
 '  cmdDelete.Enabled = False
   txtDescricao.SetFocus
Else
   rstPublicidade.CancelUpdate
   cmdAdd.Caption = "&Novo - F2"
  ' cmdDelete.Enabled = True
End If




Exit Sub
dsjkdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

 
Private Sub cmdImportarImagem_Click()
On Error GoTo skdjskdj
If rstPublicidade.AbsolutePosition > 0 Then
    Dim cNomeArquivo As String
    Dim cPastaAtual As String
    
    cPastaAtual = CurDir
    cNomeArquivo = BuscaArquivo(Me, "*.JPG", CurDir, "Localizar Imagens Publicitárias", "*.jpg", False)
    CurDir cPastaAtual
    ChDrive cPastaAtual
    
    If Dir(cNomeArquivo, vbArchive) <> "" Then
       imgPublicidade.Picture = LoadPicture(cNomeArquivo)
       FileToBlob rstPublicidade.Fields("IMAGEM"), cNomeArquivo
       
    End If
End If
Exit Sub
skdjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo skdjsk

If rstPublicidade.AbsolutePosition > 0 Then

    If Not IsNumeric(txtOrdem) Then
        MsgBox "Não foi informada a ordem de exibição da imagem", vbExclamation
        Exit Sub
    End If
    
    If imgPublicidade.Picture = 0 Then
        MsgBox "Não foi informado uma imagem", vbExclamation
        Exit Sub
    End If
    
    rstPublicidade.UpdateBatch adAffectAllChapters
    rstPublicidade.MoveNext
    rstPublicidade.MovePrevious
    'cmdDelete.Enabled = True
    cmdAdd.Caption = "&Novo - F2"

End If



Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo fjdkfjkd

If Not bFormActive Then
   Set rstPublicidade = dDaoPublicidade.Gerar_ResultSet_Editaval("select * from off_publicidade", adOpenStatic, adLockBatchOptimistic)
   SetarDataSourceCampos Me, rstPublicidade, "FrameImagem"
   Set dbgImagens.DataSource = rstPublicidade
   
   bFormActive = True
End If


Exit Sub
fjdkfjkd:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
dDaoPublicidade.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoPublicidade.FechaConexaoUniversal , True
End Sub
