VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form frmConfiguracoesBasicas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Configurações Básicas"
   ClientHeight    =   5070
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12075
   Icon            =   "frmConfiguracoesBasicas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   12075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Itens obrigatórios"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4965
      Left            =   75
      TabIndex        =   0
      Top             =   60
      Width           =   11910
      Begin TabDlg.SSTab SSTab1 
         Height          =   4395
         Left            =   210
         TabIndex        =   1
         Top             =   375
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   7752
         _Version        =   393216
         TabOrientation  =   1
         Style           =   1
         Tabs            =   2
         Tab             =   1
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "PASTAS"
         TabPicture(0)   =   "frmConfiguracoesBasicas.frx":1082
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "cmdExcluirPasta"
         Tab(0).Control(1)=   "cmdEditarPasta"
         Tab(0).Control(2)=   "cmdNovaPasta"
         Tab(0).Control(3)=   "dbgPastas"
         Tab(0).Control(4)=   "Label3"
         Tab(0).ControlCount=   5
         TabCaption(1)   =   "ARQUIVOS"
         TabPicture(1)   =   "frmConfiguracoesBasicas.frx":109E
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "Label2"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "dbgArquivos"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "cmdNovoArquivo"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).Control(3)=   "cmdEditarArquivo"
         Tab(1).Control(3).Enabled=   0   'False
         Tab(1).Control(4)=   "cmdExcluirArquivo"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).Control(5)=   "cmdLoteArquivos"
         Tab(1).Control(5).Enabled=   0   'False
         Tab(1).ControlCount=   6
         Begin VB.CommandButton cmdLoteArquivos 
            Caption         =   "Lote de Arquivos"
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
            Left            =   9570
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1230
            Width           =   1590
         End
         Begin VB.CommandButton cmdExcluirArquivo 
            Caption         =   "Excluir Arquivo"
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
            Left            =   9570
            Picture         =   "frmConfiguracoesBasicas.frx":10BA
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   2895
            Width           =   1590
         End
         Begin VB.CommandButton cmdEditarArquivo 
            Caption         =   "Editar Arquivo"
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
            Left            =   9570
            Picture         =   "frmConfiguracoesBasicas.frx":15EF
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   2055
            Width           =   1590
         End
         Begin VB.CommandButton cmdNovoArquivo 
            Caption         =   "Novo Arquivo"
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
            Left            =   9570
            Picture         =   "frmConfiguracoesBasicas.frx":1A3D
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   405
            Width           =   1590
         End
         Begin VB.CommandButton cmdExcluirPasta 
            Caption         =   "Excluir Pasta"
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
            Left            =   -65580
            Picture         =   "frmConfiguracoesBasicas.frx":1EBE
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   2655
            Width           =   1590
         End
         Begin VB.CommandButton cmdEditarPasta 
            Caption         =   "Editar Pasta"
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
            Left            =   -65580
            Picture         =   "frmConfiguracoesBasicas.frx":23F3
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   1560
            Width           =   1590
         End
         Begin VB.CommandButton cmdNovaPasta 
            Caption         =   "Novo Pasta"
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
            Left            =   -65580
            Picture         =   "frmConfiguracoesBasicas.frx":2841
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   480
            Width           =   1590
         End
         Begin MSDataGridLib.DataGrid dbgArquivos 
            Height          =   3735
            Left            =   150
            TabIndex        =   9
            Top             =   135
            Width           =   9240
            _ExtentX        =   16298
            _ExtentY        =   6588
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   15
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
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
            ColumnCount     =   7
            BeginProperty Column00 
               DataField       =   "nomearquivo"
               Caption         =   "Arquivo"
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
               DataField       =   "proc_atualizar"
               Caption         =   "Proc.Atual"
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
               DataField       =   "proc_atualizar_pasta"
               Caption         =   "Pasta"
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
            BeginProperty Column03 
               DataField       =   "acao_pos_proc"
               Caption         =   "Ação Pos-Proc."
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
            BeginProperty Column04 
               DataField       =   "crc"
               Caption         =   "CRC"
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
            BeginProperty Column05 
               DataField       =   "servidor"
               Caption         =   "Servidor"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "** SIM **"
                  FalseValue      =   "** NAO **"
                  NullValue       =   "** NAO **"
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
            EndProperty
            BeginProperty Column06 
               DataField       =   "estacao"
               Caption         =   "Estacao"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "** SIM **"
                  FalseValue      =   "** NAO **"
                  NullValue       =   "** NAO **"
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   4860,284
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   2264,882
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   3000,189
               EndProperty
               BeginProperty Column03 
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   1440
               EndProperty
               BeginProperty Column05 
               EndProperty
               BeginProperty Column06 
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgPastas 
            Height          =   3390
            Left            =   -74850
            TabIndex        =   10
            Top             =   225
            Width           =   8985
            _ExtentX        =   15849
            _ExtentY        =   5980
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   "Raiz"
               Caption         =   "Raiz"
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
               DataField       =   "pasta"
               Caption         =   "Pasta"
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
                  ColumnWidth     =   3704,882
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   4484,977
               EndProperty
            EndProperty
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFC0C0&
            BorderStyle     =   1  'Fixed Single
            Height          =   3690
            Left            =   9420
            TabIndex        =   12
            Top             =   150
            Width           =   1875
         End
         Begin VB.Label Label3 
            BackColor       =   &H00FFC0C0&
            BorderStyle     =   1  'Fixed Single
            Height          =   3420
            Left            =   -65850
            TabIndex        =   11
            Top             =   225
            Width           =   2040
         End
      End
   End
End
Attribute VB_Name = "frmConfiguracoesBasicas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActive As Boolean

Private Sub cmdEditarArquivo_Click()
On Error GoTo dksjkd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgArquivos.DataSource
If rstTmp.AbsolutePosition > 0 Then
    Dim nPosicao As Integer
    nPosicao = rstTmp.AbsolutePosition
    frmAtualizacao_Arquivo_Obrigatorio.idArquivo = rstTmp.Fields("id").Value
    frmAtualizacao_Arquivo_Obrigatorio.Show 1
    IniciarUI_Grid_Arquivos
    Set rstTmp = dbgArquivos.DataSource
    rstTmp.AbsolutePosition = nPosicao
End If

Exit Sub
dksjkd:
MsgBox Err.Description

End Sub

Private Sub cmdEditarPasta_Click()
On Error GoTo dksjkd
    
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgPastas.DataSource
If rstTmp.AbsolutePosition > 0 Then
    frmAtualizacaoPastaObrigatoria.ID = rstTmp.Fields("id").Value
    frmAtualizacaoPastaObrigatoria.Show 1
    IniciarUI_Grid_Pastas
End If

Exit Sub
dksjkd:
    MsgBox Err.Description
    

End Sub

Private Sub cmdExcluirArquivo_Click()
On Error GoTo skdjskk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgArquivos.DataSource

If rstTmp.AbsolutePosition > 0 Then
    If MsgBox("CONFIRMA A EXCLUSÃO DO ARQUIVO?", vbQuestion + vbYesNo) = vbYes Then
       If CFG_Arquivo_Excluir(rstTmp.Fields("ID").Value) Then
          IniciarUI_Grid_Arquivos
          MsgBox "ARQUIVO EXCLUÍDO COM SUCESSO", vbInformation
       Else
         MsgBox "NÃO FOI POSSÍVEL EXCLUIR O ARQUIVO", vbExclamation
       End If
    End If
End If

Exit Sub
skdjskk:
MsgBox Err.Description

End Sub

Private Sub cmdExcluirPasta_Click()
On Error GoTo dksjkd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgPastas.DataSource
If rstTmp.AbsolutePosition > 0 Then
    'frmAtualizacaoPasta.ID_DU = rstTmp.Fields("id_DU").Value
    If MsgBox("CONFIRMA A EXCLUSÃO DA PASTA DA ATUALIZAÇÃO?", vbQuestion + vbYesNo) = vbYes Then
        If CFG_Pasta_Excluir(rstTmp.Fields("id").Value) Then
           IniciarUI_Grid_Pastas
           MsgBox "OPERAÇÃO REALIZADA COM SUCESSO", vbInformation
        Else
           MsgBox "NÃO FOI POSSÍVEL REALIZAR A OPERAÇÃO SOLICITADA", vbExclamation
        End If
    End If
End If

Exit Sub
dksjkd:
MsgBox Err.Description


End Sub

Private Sub cmdLoteArquivos_Click()
On Error GoTo sdsjkd

Dim clArquivos As New Collection
Set clArquivos = BuscaArquivo_2("*.sql;*.txt", CFG_PastaDeTrabalho, "SELECIONE OS ARQUIVOS", False)
If clArquivos.count > 0 Then
   If MsgBox("CONFIRMA A INCLUSÃO DOS ARQUIVOS ?", vbQuestion + vbYesNo) = vbYes Then
      frmAtualizacao_PastaPadraoLoteArquivos.Show 1
      Dim cPastaPadrao As String
      cPastaPadrao = frmAtualizacao_PastaPadraoLoteArquivos.cPastaPadrao
      If CFG_Arquivo_Lote(clArquivos, cPastaPadrao) Then
         IniciarUI_Grid_Arquivos
         MsgBox "OPERAÇÃO REALIZADA COM SUCESSO", vbInformation
      Else
         MsgBox "NÃO FOI POSSÍVEL REALIZAR A OPERAÇÃO SOLICITADA", vbExclamation
      End If
   End If
End If


Exit Sub
sdsjkd:
MsgBox Err.Description
End Sub

Private Sub cmdNovaPasta_Click()
On Error GoTo dksjkd

frmAtualizacaoPastaObrigatoria.ID = 0
frmAtualizacaoPastaObrigatoria.Show 1
IniciarUI_Grid_Pastas


Exit Sub
dksjkd:
MsgBox Err.Description
End Sub

Private Sub cmdNovoArquivo_Click()
On Error GoTo dksjkd

    'frmAtualizacao_Arquivo_Obrigatorio.IDAtualizacao = rstTmp.Fields("id").Value
    frmAtualizacao_Arquivo_Obrigatorio.idArquivo = 0
    frmAtualizacao_Arquivo_Obrigatorio.Show 1
    IniciarUI_Grid_Arquivos
Exit Sub
dksjkd:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    bFormActive = True
    If Not IniciarUI Then Unload Me
End If
End Sub

Function IniciarUI() As Boolean
On Error GoTo skjdksjk

If Not IniciarUI_Grid_Pastas Then Exit Function
If Not IniciarUI_Grid_Arquivos Then Exit Function


IniciarUI = True

Exit Function
skjdksjk:
MsgBox Err.Description

End Function
Function IniciarUI_Grid_Arquivos() As Boolean
On Error GoTo skjdksjk

Set dbgArquivos.DataSource = CFG_Arquivo_Listar_2()

IniciarUI_Grid_Arquivos = True

Exit Function
skjdksjk:
MsgBox Err.Description

End Function


Function IniciarUI_Grid_Pastas() As Boolean
On Error GoTo skjdksjk

Set dbgPastas.DataSource = CFG_Pasta_Listar()

IniciarUI_Grid_Pastas = True

Exit Function
skjdksjk:
MsgBox Err.Description

End Function

Private Sub Form_Unload(Cancel As Integer)
    bFormActive = False
End Sub



