VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmCatalogoItens 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Itens do Catalogo"
   ClientHeight    =   8910
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11925
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8910
   ScaleWidth      =   11925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pesquisar Produto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4845
      Left            =   105
      TabIndex        =   5
      Top             =   3120
      Width           =   11760
      Begin VB.CheckBox chkExibirApenasNaovinculados 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Exibir apenas produtos não vinculados"
         Height          =   405
         Left            =   5625
         TabIndex        =   27
         Top             =   2430
         Width           =   2205
      End
      Begin MSDataListLib.DataCombo dcGrupo 
         Height          =   315
         Left            =   4200
         TabIndex        =   20
         Top             =   435
         Width           =   3660
         _ExtentX        =   6456
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "TODOS"
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Remover Selecionar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1845
         TabIndex        =   18
         Top             =   2475
         Width           =   1845
      End
      Begin VB.Frame Frame5 
         Caption         =   "Preços"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1965
         Left            =   7875
         TabIndex        =   16
         Top             =   2775
         Width           =   3825
         Begin MSDataGridLib.DataGrid dbgPrecos 
            Bindings        =   "frmCatalogoItens.frx":0000
            Height          =   1575
            Left            =   105
            TabIndex        =   17
            Top             =   240
            Width           =   3570
            _ExtentX        =   6297
            _ExtentY        =   2778
            _Version        =   393216
            AllowUpdate     =   0   'False
            Appearance      =   0
            BackColor       =   12648447
            ForeColor       =   0
            HeadLines       =   1
            RowHeight       =   18
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   "descricao"
               Caption         =   "Tabela"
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
               DataField       =   "precovenda"
               Caption         =   "Preço"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               MarqueeStyle    =   3
               BeginProperty Column00 
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1904,882
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1049,953
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Distribuição do Estoque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1425
         Left            =   7875
         TabIndex        =   13
         Top             =   1380
         Width           =   3825
         Begin MSDataGridLib.DataGrid dbgDistibuicaoEstoque 
            Bindings        =   "frmCatalogoItens.frx":001D
            Height          =   1050
            Left            =   105
            TabIndex        =   14
            Top             =   240
            Width           =   3570
            _ExtentX        =   6297
            _ExtentY        =   1852
            _Version        =   393216
            AllowUpdate     =   0   'False
            Appearance      =   0
            BackColor       =   12648447
            ForeColor       =   0
            HeadLines       =   1
            RowHeight       =   18
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   "NomeFilial"
               Caption         =   "Local"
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
               DataField       =   "Estoque"
               Caption         =   "Quantidade"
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
               MarqueeStyle    =   3
               BeginProperty Column00 
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1904,882
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1049,953
               EndProperty
            EndProperty
         End
      End
      Begin VB.CommandButton cmdSelecionar 
         Caption         =   "Incluir no Catálogo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3720
         TabIndex        =   11
         Top             =   2475
         Width           =   1770
      End
      Begin VB.CommandButton cmdSelecionarTudo 
         Caption         =   "Selecionar Tudo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   2475
         Width           =   1695
      End
      Begin VB.ListBox listProduto 
         BackColor       =   &H00E0E0E0&
         Height          =   1635
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   780
         Width           =   7680
      End
      Begin VB.TextBox txtPesquisar 
         Height          =   345
         Left            =   150
         TabIndex        =   7
         Top             =   435
         Width           =   4005
      End
      Begin MSDataGridLib.DataGrid DbgOpcoesItem 
         Bindings        =   "frmCatalogoItens.frx":003A
         Height          =   1815
         Left            =   120
         TabIndex        =   12
         Top             =   2835
         Width           =   7710
         _ExtentX        =   13600
         _ExtentY        =   3201
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BackColor       =   12648447
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   18
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   9
         BeginProperty Column00 
            DataField       =   "codicorprod"
            Caption         =   "Cod.Cor"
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
            DataField       =   "Cor"
            Caption         =   "Cor"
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
            DataField       =   "Tamanho"
            Caption         =   "Tamanho"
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
            DataField       =   "Estoque"
            Caption         =   " Estoque"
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
            DataField       =   "Referencia"
            Caption         =   "Referência"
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
            DataField       =   "estoque"
            Caption         =   "Estoque"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "###0.00  "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "Reserva"
            Caption         =   "Reserva"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "###0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column07 
            DataField       =   "disponivel"
            Caption         =   "Disponível"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "###0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column08 
            DataField       =   "codbarraforn"
            Caption         =   "Cod Barra"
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
            MarqueeStyle    =   3
            BeginProperty Column00 
               ColumnWidth     =   884,976
            EndProperty
            BeginProperty Column01 
               DividerStyle    =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1920,189
            EndProperty
            BeginProperty Column02 
               DividerStyle    =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   794,835
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               ColumnWidth     =   734,74
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1620,284
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               DividerStyle    =   1
               Object.Visible         =   0   'False
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column06 
               Alignment       =   1
               Object.Visible         =   0   'False
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column07 
               Alignment       =   1
               Object.Visible         =   0   'False
               ColumnWidth     =   30,047
            EndProperty
            BeginProperty Column08 
            EndProperty
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcSubGrupo 
         Height          =   315
         Left            =   7875
         TabIndex        =   22
         Top             =   435
         Width           =   3780
         _ExtentX        =   6668
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "TODOS"
      End
      Begin MSDataListLib.DataCombo dcFornecedor 
         Height          =   315
         Left            =   7875
         TabIndex        =   26
         Top             =   1020
         Width           =   3780
         _ExtentX        =   6668
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "TODOS"
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor"
         Height          =   240
         Left            =   7860
         TabIndex        =   25
         Top             =   780
         Width           =   930
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "SubGrupo"
         Height          =   240
         Left            =   7860
         TabIndex        =   21
         Top             =   180
         Width           =   930
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Grupo"
         Height          =   240
         Left            =   4200
         TabIndex        =   19
         Top             =   180
         Width           =   1890
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Produto"
         Height          =   240
         Left            =   165
         TabIndex        =   6
         Top             =   225
         Width           =   690
      End
   End
   Begin VB.Frame Frame2 
      Height          =   960
      Left            =   60
      TabIndex        =   2
      Top             =   7905
      Width           =   11700
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar"
         Height          =   765
         Left            =   4740
         Picture         =   "frmCatalogoItens.frx":0057
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   165
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   795
         Left            =   30
         TabIndex        =   4
         Top             =   120
         Width           =   11595
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Itens do Catálogo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2985
      Left            =   105
      TabIndex        =   0
      Top             =   105
      Width           =   11730
      Begin VB.TextBox txtPesquisarnome 
         Height          =   300
         Left            =   1500
         TabIndex        =   24
         ToolTipText     =   "Pesquisar o nome"
         Top             =   360
         Width           =   8400
      End
      Begin VB.TextBox txtPesquisarCodigo 
         Height          =   300
         Left            =   90
         TabIndex        =   23
         ToolTipText     =   "Pesquisar o código"
         Top             =   375
         Width           =   1335
      End
      Begin VB.CommandButton cmdApagarTudo 
         Caption         =   "&Apagar Tudo"
         Height          =   765
         Left            =   10470
         Picture         =   "frmCatalogoItens.frx":0C59
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   2040
         Width           =   1095
      End
      Begin VB.CommandButton cmdApagarItem 
         Caption         =   "&Apagar item"
         Height          =   765
         Left            =   10440
         Picture         =   "frmCatalogoItens.frx":18CF
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   255
         Width           =   1095
      End
      Begin MSDataGridLib.DataGrid dbgProdutos 
         Height          =   2070
         Left            =   90
         TabIndex        =   1
         Top             =   720
         Width           =   10245
         _ExtentX        =   18071
         _ExtentY        =   3651
         _Version        =   393216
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
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "codigo"
            Caption         =   "Código"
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
            DataField       =   "nome"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   8414,93
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmCatalogoItens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public clListaCampos As Collection
Public rstTmpBuscaProduto As ADODB.Recordset
Public dDaoDinnamus As New DAO_DinnamuS.conexao
Public idCatalogo As Integer
Private pPesquisar As New MetodosDeNegocio
Private bIgnorarAtualizarList As Boolean

Private Sub chkExibirApenasNaovinculados_Click()
PesquisarProduto txtPesquisar

End Sub

Private Sub cmdApagarItem_Click()
On Error GoTo skdjksj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgProdutos.DataSource

If rstTmp.AbsolutePosition > 0 Then
   Dim ID As Integer
   ID = rstTmp.Fields("id").Value
   
   If MsgBox("Confirma a exclusão do item do catalogo", vbQuestion + vbYesNo) = vbYes Then
       dDaoDinnamus.ExecutaSQL "delete from catalogoitens where id=" & ID
       iniciarUI_dbg
   End If
   
End If


Exit Sub
skdjksj:
MsgBox Err.Description
End Sub

Private Sub cmdApagarTudo_Click()
On Error GoTo skdjskd
If MsgBox("Confirma a exclusão de todo os itens do catálogo", vbQuestion + vbYesNo) = vbYes Then
   dDaoDinnamus.ExecutaSQL "delete from catalogoitens where idcatalogo=" & idCatalogo
   iniciarUI_dbg
      
End If


Exit Sub
skdjskd:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdSelecionar_Click()
On Error GoTo vfkgjfkj

If listProduto.ListCount > 0 Then
   Dim bSelecionado As Boolean
   
   For i = 0 To listProduto.ListCount - 1
      If listProduto.Selected(i) Then
        bSelecionado = True
        Exit For
      End If
   Next
   If Not bSelecionado Then
       MsgBox "Selecione algum item para executar esta operação"
      Exit Sub
   End If
    If MsgBox("Confirma a inclusão dos itens selecionados", vbQuestion + vbYesNo, "Incluir itens") = vbYes Then
       If incluirProdutos() Then
          iniciarUI_dbg
          
          MsgBox "Produto(s) incluido(s) com sucesso", vbInformation
       Else
          MsgBox "Não foi possível incluir o(s) produto(s)", vbInformation
    
       End If
    End If
End If


Exit Sub
vfkgjfkj:
MsgBox Err.Description
End Sub
Private Function incluirProdutos() As Boolean
On Error GoTo sdskjk

dDaoDinnamus.IniciarTransaction

If incluirProdutos_Acao() Then
   dDaoDinnamus.GravarTransacao
   incluirProdutos = True
Else
   dDaoDinnamus.DefazerTransacao
End If


Exit Function
sdskjk:
MsgBox Err.Description
End Function
Private Function incluirProdutos_Acao() As Boolean
On Error GoTo sdskjk
Dim rstTmp As New ADODB.Recordset
   
For i = 0 To listProduto.ListCount - 1
   If listProduto.Selected(i) Then
    cCodigo = retornarCodigoProduto(listProduto.List(i))
    
    If Len(Trim(cCodigo)) > 0 Then
         Set rstTmp = dDaoDinnamus.GerarResultSet("select chaveunica from cadproduto where codigo=" & cCodigo)
         If rstTmp.RecordCount > 0 Then
              If rstTmp.RecordCount > 0 Then
                 Dim cpchaveunica As Double
                 cpchaveunica = rstTmp.Fields("chaveunica").Value
                 
                 If dDaoDinnamus.GerarResultSet("select 1 from catalogoitens where idcatalogo=" & idCatalogo & " and cpchaveunica=" & cpchaveunica).RecordCount = 0 Then
                     dDaoDinnamus.ExecutaSQL "insert into catalogoitens(id,idcatalogo,cpchaveunica) values (" & dDaoDinnamus.GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "") & "," & idCatalogo & "," & cpchaveunica & ")"
                 End If
              End If
         End If
    End If
   End If
   
Next

incluirProdutos_Acao = True

Exit Function
sdskjk:
MsgBox Err.Description
End Function

Private Sub cmdSelecionarTudo_Click()
On Error GoTo kdjfk
bIgnorarAtualizarList = True
For i = 0 To listProduto.ListCount - 1
    listProduto.Selected(i) = True
Next

bIgnorarAtualizarList = False
AtualizarGrid
Exit Sub
kdjfk:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()

End Sub

Private Sub Command1_Click()
On Error GoTo kdjfk
bIgnorarAtualizarList = True
For i = 0 To listProduto.ListCount - 1
    listProduto.Selected(i) = False
Next
bIgnorarAtualizarList = False
AtualizarGrid

Exit Sub
kdjfk:
MsgBox Err.Description
End Sub

Private Sub Command2_Click()

End Sub

Private Sub DbgOpcoesItem_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdlsdlk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = DbgOpcoesItem.DataSource
If rstTmp.AbsolutePosition > 0 Then
    Set dbgDistibuicaoEstoque.DataSource = Preenche_dbgDistibuicaoEstoque(rstTmp.Fields("chaveunica").Value, 0)
      Set dbgPrecos.DataSource = Preenche_dbgPrecos(rstTmp.Fields("chaveunica").Value)
End If


Exit Sub
sdlsdlk:
MsgBox Err.Description
End Sub

Private Sub dcFornecedor_Change()
PesquisarProduto txtPesquisar

End Sub

Private Sub dcFornecedor_LostFocus()
If Len(Trim(dcFornecedor)) = 0 Then
    dcSubGrupo = "TODOS"
End If
End Sub

Private Sub dcGrupo_Change()
PesquisarProduto txtPesquisar
End Sub

Private Sub dcSubGrupo_Change()
PesquisarProduto txtPesquisar
End Sub

Private Sub Form_Activate()
If Not iniciarUI() Then Unload Me
End Sub

Private Sub listProduto_Click()
If Not bIgnorarAtualizarList Then
    AtualizarGrid
End If
End Sub

Private Sub listProduto_ItemCheck(Item As Integer)
Debug.Print Item
End Sub

Private Sub listProduto_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown Or KeyCode = vbKeyUp Then
  ' atualizarGrid
End If

End Sub

Private Sub Text1_Change()

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

End Sub

Private Sub txtPesquisar_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
   PesquisarProduto txtPesquisar
End If
End Sub
Private Function retornarCodigoProduto(Item As String) As String
On Error GoTo sdkjsk


'Dim item As String
'item = listProduto.List(listProduto.ListIndex)
Dim npos1 As Integer
Dim cCodigo As String
nPos = InStr(Item, "- ( ")
nPostermino = InStr(Item, ") -")
cCodigo = Trim(Mid(Item, nPos + 3, nPostermino - nPos - 3))

retornarCodigoProduto = cCodigo

Exit Function
sdkjsk:
MsgBox Err.Description
End Function

Private Sub AtualizarGrid()
On Error GoTo fdfkdll

If listProduto.ListIndex >= 0 Then
   Dim Item As String
   Item = listProduto.List(listProduto.ListIndex)
  
   cCodigo = retornarCodigoProduto(Item)
   
   Debug.Print cCodigo
   Dim rstTmp As New ADODB.Recordset
   Dim nLoja As Integer
    nLoja = Form1.lojaAtual.Recordset.Fields("codigo").Value
    
    Dim nTabela As Integer
    nTabela = RetornaCodigoTabelaDePreco(frmCatalogo.dDAoCat.GetObjetoConexao, True)
    
    Dim nFilail As Integer
    nFilail = RetornaCodigoFilialPadrao(nLoja)
    Dim cColecao As New Collection
   
    Set rstTmp = PreencheGridOpcoes(CDbl(cCodigo), nLoja, nTabela, True, True, , , nFilail)
    Set DbgOpcoesItem.DataSource = rstTmp
    

   
End If



Exit Sub
fdfkdll:
MsgBox Err.Description
Resume Next
End Sub
Private Function iniciarUI() As Boolean
On Error GoTo DKFJDKJ
 If Not iniciarUI_dbg() Then
    Exit Function
 End If
 
 If Not iniciardcGrupo() Then Exit Function

If Not iniciardcFornecedor() Then Exit Function
iniciarUI = True

Exit Function
DKFJDKJ:
MsgBox Err.Description
End Function
Private Function iniciarUI_dbg() As Boolean
On Error GoTo DKFJDKJ

Set dbgProdutos.DataSource = dDaoDinnamus.GerarResultSet("SELECT   distinct ci.id,  cp.Codigo, cp.nome  " & _
"FROM         cadproduto cp INNER JOIN " & _
                      "itensgradeproduto ig ON cp.chaveunica = ig.codigo INNER JOIN  " & _
                      "catalogoitens ci ON cp.chaveunica = ci.cpchaveunica and ci.idcatalogo=" & idCatalogo)



iniciarUI_dbg = True

Exit Function
DKFJDKJ:
MsgBox Err.Description
End Function

Private Function PesquisarProduto(cTexto As String) As Boolean
On Error GoTo sdskj

listProduto.Clear

If Not IsNumeric(dcFornecedor.BoundText) And Not IsNumeric(dcGrupo.BoundText) And Not IsNumeric(dcSubGrupo.BoundText) And Len(Trim(txtPesquisar)) = 0 Then
   Exit Function
End If

Dim nLoja As Integer
nLoja = Form1.lojaAtual.Recordset.Fields("codigo").Value

Dim nTabela As Integer
nTabela = RetornaCodigoTabelaDePreco(frmCatalogo.dDAoCat.GetObjetoConexao, True)

Dim nFilail As Integer
nFilail = RetornaCodigoFilialPadrao(nLoja)
Dim cColecao As New Collection

Dim nRetorno As Boolean
Set cColecao = LocalizacaoRapidaProduto(cTexto, nLoja, True, nTabela, 0 _
, , , True, False, nFilail, True, IIf(IsNumeric(dcGrupo.BoundText), dcGrupo.BoundText, ""), _
IIf(IsNumeric(dcSubGrupo.BoundText), dcSubGrupo.BoundText, ""), _
IIf(IsNumeric(dcFornecedor.BoundText), dcFornecedor.BoundText, ""), chkExibirApenasNaovinculados.Value)

If Not cColecao Is Nothing And cColecao.Count > 0 Then
    'listProduto.Clear
    
    For i = 1 To cColecao.Count
     
        listProduto.AddItem cColecao(i)
        
    Next
    AtualizarGrid

End If

Exit Function
sdskj:
MsgBox Err.Description
End Function

Function LocalizacaoRapidaProduto(cTextoBusca As String, nLojaLocalizacaoRapida As Integer, _
bPermitirVendaSemEstoque As Boolean, nTabelaPreco As Integer, nIG_ChaveUnica As Double, _
Optional nIDLinhaItens As Double, Optional nQtSolicitada As Currency, Optional bManterFormVisivel As Boolean, _
Optional bSolicitarQuantidade As Boolean, Optional nCodigoFilial As Integer, Optional nNaoExibirForm As Boolean, _
Optional codigogrupo As String, Optional codigosubgrupo As String, Optional idunicoFornecedor As String, _
Optional exibirApenasNaovinculados As Boolean) As Collection

On Error GoTo skjdkdjs
Dim clLista As New Collection
Dim bRetorno As Boolean
Dim bAchouProduto As Boolean
Dim cStringSQL As String
Dim cStringSQL_BuscaEquivalencia As String
Dim cStringSQL_SelectPadrao As String
Dim cStringSQL_WherePadrao As String
Dim pProdutoSelecionadoBuscaRapida  As New Produto
Dim bBuscaPeloCodigo As Boolean
cStringSQLFixa_BuscaEquivalencia = "inner join itensgradeproduto_Busca_Extra igbe on ig.chaveunica=igbe.codigo_grade "
If clListaCampos Is Nothing Then
    Set clListaCampos = MontaListaCampos(nLojaLocalizacaoRapida)
End If
cStringSQL_SelectPadrao = "select distinct     cp.codigo  ,cp.nome,cp.chaveunica   " & _
                    "from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica  "
                    
                    
If IsNumeric(idunicoFornecedor) Then
    cStringSQL_SelectPadrao = cStringSQL_SelectPadrao & " inner join forneceproduto f on cp.chaveunica=f.codigo "
End If
                    

cStringSQL_WherePadrao = "where  isnull(cp.ativado,0)=1   and cp.loja=" & nLojaLocalizacaoRapida & _
IIf(Len(Trim(codigogrupo)) > 0, " and cp.grupo=" & codigogrupo, "") & IIf(Len(Trim(codigosubgrupo)) > 0, " and subgrupo=" & codigosubgrupo, "") & _
 IIf(Len(Trim(idunicoFornecedor)) > 0, " and f.codigoforn=" & idunicoFornecedor, "")
 
Dim bPodeProcurar As Boolean
For i = 1 To clListaCampos.Count
    cStringSQL = cStringSQL_SelectPadrao & IIf(Trim(UCase(clListaCampos(i))) = "IGBE.CODIGO", cStringSQLFixa_BuscaEquivalencia, "") & cStringSQL_WherePadrao
    
    If nIG_ChaveUnica = 0 Then
        If Len(Trim(cTextoBusca)) > 0 Then
            If clListaCampos(i) = "cp.nome" Then
               cStringSQL = cStringSQL & " and " & clListaCampos(i) & " like '" & cTextoBusca & "%'"
            Else
               cStringSQL = cStringSQL & " and " & clListaCampos(i) & "='" & cTextoBusca & "'"
            End If
       End If
    Else
       cStringSQL = cStringSQL & " and IG.CHAVEUNICA=" & nIG_ChaveUnica
    End If
    
    If UCase(clListaCampos(i)) = "CP.CODIGO" Then
       If Not Trim(cTextoBusca) Like String(Len(Trim(cTextoBusca)), "#") Or Len(Trim(cTextoBusca)) > 8 Then  'Limite do campo inteiro
          bPodeProcurar = False
       Else
          bPodeProcurar = True
       End If
    Else
       bPodeProcurar = True
    End If
    
    If bPodeProcurar Then
        cStringSQL = cStringSQL & " order by cp.nome"
        Debug.Print cStringSQL
        Set rstTmpBuscaProduto = dDaoDinnamus.GerarResultSet(cStringSQL)
        If rstTmpBuscaProduto.RecordCount > 0 Then
           bAchouProduto = True
           If UCase(clListaCampos(i)) = "CP.CODIGO" Then
              bBuscaPeloCodigo = True
           End If
           i = clListaCampos.Count + 1
        End If
    End If
Next

If bAchouProduto Then
   If rstTmpBuscaProduto.RecordCount >= 1 Then
      rstTmpBuscaProduto.MoveFirst
      Dim cItem As String
      Dim cIdCatalogos As String
      While Not rstTmpBuscaProduto.EOF
             'Set rstTmp = LocalizarItem(CStr(rstTmpBuscaProduto!Codigo), nLojaLocalizacaoRapida, True, nCodigoFilial)
              cItem = rstTmpBuscaProduto.Fields("nome").Value & " - ( " & rstTmpBuscaProduto.Fields("codigo").Value & " ) -"
              cIdCatalogos = getCatalogosDoItens(rstTmpBuscaProduto.Fields("chaveunica").Value)
              If exibirApenasNaovinculados And Len(Trim(cIdCatalogos)) > 0 Then
                 cItem = ""
              End If
              If Len(Trim(cItem)) > 0 Then
                  If Len(Trim(cIdCatalogos)) > 0 Then
                     cItem = cItem & " Catalogos vinculados :  " & cIdCatalogos
                  End If
                  clLista.Add cItem, CStr(rstTmpBuscaProduto.Fields("codigo").Value)
             End If
             
              rstTmpBuscaProduto.MoveNext
      Wend
   End If
Else
   cMensagem = "PRODUTO NÃO LOCALIZADO"
End If

Set LocalizacaoRapidaProduto = clLista

Exit Function
skjdkdjs:
MsgBox Err.Description

End Function

Function getCatalogosDoItens(cpchaveunica As Double) As String
On Error GoTo skdjskjd
Dim cret As String
Dim retTmp As New ADODB.Recordset
Set retTmp = dDaoDinnamus.GerarResultSet("select idcatalogo from catalogoitens where cpchaveunica=" & cpchaveunica)
If retTmp.RecordCount > 0 Then
   While Not retTmp.EOF
        cret = cret & IIf(Len(Trim(cret)) > 0, ",", "") & retTmp.Fields("idcatalogo").Value
        retTmp.MoveNext
   Wend
End If

getCatalogosDoItens = cret
Exit Function
skdjskjd:
MsgBox Err.Description
End Function



Function LocalizarItem(cTextoBuscaProduto As String, nLoja As Integer, bExibirItemSemEstoque As Boolean, nFilial As Integer, Optional cAplicacao As String) As ADODB.Recordset
On Error GoTo DKFJDKJ
Dim cStringSQL As String

cStringSQL = "select distinct  cp.codigonbn, cp.finalidade, isnull(cp.bloquearnegativo,0) bloquearnegativo, (case when isnull(cp.TributaçãoIPI,0)=2 then cp.PercentualIPI else 0 end ) IPI ,cp.chaveunica,cp.codigo,cp.nome,cp.nomeimpresso,cp.percentualdeicms,cp.UltimoPreco,cp.[TributaçãoIcms],cp.PermitirDesconto,cp.unidade,cp.localizacao, case when isnull(cp.PermitirDesconto,0)=1  and getdate()>cp.DescPermitidoDe and getdate() <=cp.DescPermitidoA then cp.DescPermitido else 0 end  DescPermitido ,cp.lote,isnull(cp.bloqueado,0) bloqueado, " & _
" ISNULL(CP.ESTOQUEIDEAL,0) IDEAL,ISNULL(CP.MAXIMO,0) MAXIMO,ISNULL(CP.MINIMO,0) MINIMO, " & _
" cp.DescPermitidoDe,cp.DescPermitidoA  from Cadproduto cp " & _
" inner join itensgradeproduto ig on ig.codigo=cp.chaveunica " & _
IIf(Not bExibirItemSemEstoque, " inner join estoquefilial ef on ig.chaveunica =ef.CodigoProduto ", "") & _
" where isnull(cp.ativado,0)=1 and cp.loja=" & nLoja & _
IIf(Not bExibirItemSemEstoque, " and isnull(ef.estoque,0)>0 and ef.codigofilial=" & nFilial, "") & _
IIf(Replace(cTextoBuscaProduto, ",", "") Like Repli("[0-9]", Len(Replace(cTextoBuscaProduto, ",", ""))) And InStr(cTextoBuscaProduto, " ") = 0, " AND cp.codigo" & IIf(InStr(cTextoBuscaProduto, ",") > 0, " in (" & cTextoBuscaProduto & ")", "=" & cTextoBuscaProduto), " and cp.nome like '" & cTextoBuscaProduto & "%'") & _
IIf(Len(Trim(cAplicacao)) > 0, " and cp.finalidade like '%" & cAplicacao & "%'", "") & _
" order by cp.nome"

Set LocalizarItem = New ADODB.Recordset

'  LocalizarItem.Open cStringSQL, dDaoDinnamus.GetObjetoConexao, adOpenStatic, adLockOptimistic

Set LocalizarItem = dDaoDinnamus.GerarResultSet(cStringSQL)


Exit Function
DKFJDKJ:
MsgBox Err.Description

End Function


Function PreencheGridOpcoes(nChaveunicaCadproduto As Double, nLoja As Integer, nTabelaDePreco As Integer, bExibirItemSemEstoque As Boolean, bReservaItem As Boolean, Optional nIG_ChaveUnica As Double, Optional nIDNumeroItens As Double, Optional nCodigoFilial) As ADODB.Recordset
On Error GoTo kfjdkjfkd
Dim cStringSQL As String

cStringSQL = "select ig.codicorprod,ig.chaveunica, ig.cor,ig.tamanho,ig.referencia,ig.codbarraint,ig.codbarraforn,(select top 1 ef.Estoque from estoquefilial ef where ef.codigoproduto=ig.chaveunica and ef.codigofilial=" & nCodigoFilial & ") Estoque,itp.precovenda Venda " & _
            IIf(True, ", isnull((select isnull(sum(Quantidade),0) from vw_reserva_item vw_ri where vw_ri.codprod=ig.chaveunica " & IIf(nIDNumeroItens > 0, " and vw_ri.idunico<>" & nIDNumeroItens, "") & "),0) Reserva ", "") & _
            IIf(True, ", isnull(ig.estoqueinicial,0) - (select isnull(sum(Quantidade),0) Quantidade from vw_reserva_item vw_ri where vw_ri.codprod=ig.chaveunica " & IIf(nIDNumeroItens > 0, " and vw_ri.idunico<>" & nIDNumeroItens, "") & ") Disponivel ", ",ig.EstoqueInicial Disponivel") & _
            " from Itensgradeproduto ig " & _
            " inner join cadproduto cp on cp.chaveunica=ig.codigo Inner join ItensTabelaPreco itp on Itp.CodigoProduto=ig.chaveunica " & _
            IIf(Not bExibirItemSemEstoque, " inner join estoquefilial ef on ig.chaveunica =ef.CodigoProduto ", "") & _
            " where cp.chaveunica=ig.codigo and " & IIf(Not bExibirItemSemEstoque, " isnull(ef.estoque,0)>0 and ef.codigofilial=" & nCodigoFilial & "  and ", "") & " cp.codigo=" & nChaveunicaCadproduto & " and ig.Loja=" & nLoja & " and itp.Codigo=" & nTabelaDePreco & _
            " group by ig.codicorprod,ig.chaveunica, ig.cor,ig.tamanho,ig.referencia,ig.EstoqueInicial ,ig.codbarraint,ig.codbarraforn,itp.precovenda  order by ig.cor,ig.tamanho "
            
Set PreencheGridOpcoes = dDaoDinnamus.GerarResultSet(cStringSQL)


Exit Function
kfjdkjfkd:
MsgBox Err.Description

End Function

Function Preenche_dbgDistibuicaoEstoque(nChaveUnicaItensgradeProduto As Double, nLoja As Integer) As ADODB.Recordset
On Error GoTo kfjskjdksj
Dim cStringSQL As String
Dim rstTmp As ADODB.Recordset

cStringSQL = "select f.CodigoFilial,f.NomeFilial,ef.Estoque from estoquefilial ef inner join Filial f " & _
             "on f.codigofilial=ef.Codigofilial where ef.CodigoProduto=" & nChaveUnicaItensgradeProduto & "  ORDER BY EF.CODIGOFILIAL"

Set rstTmp = dDaoDinnamus.GerarResultSet(cStringSQL)

Set Preenche_dbgDistibuicaoEstoque = rstTmp

Exit Function
kfjskjdksj:
MsgBox Err.Description
End Function


Function Preenche_dbgPrecos(nChaveUnicaItensgradeProduto As Double) As ADODB.Recordset
On Error GoTo kfjskjdksj
Dim cStringSQL As String
Dim rstTmp As ADODB.Recordset

cStringSQL = "select tp.descricao,itp.precovenda from tabeladepreco tp, itenstabelapreco itp  " & _
             "where tp.chaveunica=itp.codigo and itp.codigoproduto=" & nChaveUnicaItensgradeProduto

Set rstTmp = dDaoDinnamus.GerarResultSet(cStringSQL)

Set Preenche_dbgPrecos = rstTmp

Exit Function
kfjskjdksj:
MsgBox Err.Description
End Function


Function PreencheGridLote(nIDChaveUnica As Double) As ADODB.Recordset
On Error GoTo kjksjdksjk
Dim cStringSQL As String

cStringSQL = "select lt.IdLote,lt.DataValidade,lt.DataFabricacao, fb.nome Fabricante , iglp.qtUnidadeProduto from lotes lt " & _
             " inner join fabricante fb on lt.Fabricante=fb.codigo " & _
             " inner join itensgradeproduto_lotes iglp on iglp.idLote=lt.idLote where iglp.qtUnidadeProduto > 0 and iglp.idProduto=" & nIDChaveUnica & _
             " order by lt.DataValidade"

Set PreencheGridLote = dDaoDinnamus.GerarResultSet(cStringSQL)

Exit Function
kjksjdksjk:
MsgBox Err.Description
End Function

Function MontaListaCampos(nLojaMontaLista As Integer) As Collection
On Error GoTo dkjdkjfkd

Dim clCampos As New Collection
Dim vrLista As Variant

vrLista = Split(dDaoDinnamus.GerarResultSet("select isnull(SequenciaBusca,'codbarraint') SequenciaBusca from lojas where codigo=" & nLojaMontaLista)!SequenciaBusca, ";")

For i = 0 To UBound(vrLista)
   clCampos.Add vrLista(i)
Next

If clCampos.Count = 0 Then
  clListaCampos.Add "ig.codbarraint"
  clListaCampos.Add "ig.codbarraforn"
  clListaCampos.Add "ig.referencia"
 
End If

  clCampos.Add "cp.nome"

Set MontaListaCampos = clCampos

Exit Function
dkjdkjfkd:
MsgBox Err.Description
End Function

Private Sub dcSubgrupo_GotFocus()
On Error GoTo sdkjdk

If IsNumeric(dcGrupo.BoundText) Then

 Set dcSubGrupo.RowSource = frmCatalogo.dDAoCat.GerarResultSet("select s.codigo,s.descricao from subgrupo s , grupo g where g.chaveunica=s.codgrupo   and g.codigo=" & dcGrupo.BoundText & " order by s.descricao")
 dcSubGrupo.ListField = "descricao"
 dcSubGrupo.BoundColumn = "codigo"
Else
    Set dcSubGrupo.RowSource = Nothing
 
 End If
 
 

Exit Sub
sdkjdk:
MsgBox Err.Description
End Sub

Private Sub dcSubgrupo_LostFocus()
If Len(Trim(dcSubGrupo)) = 0 Then
    dcSubGrupo = "TODOS"
End If
End Sub

 Private Sub dcGrupo_LostFocus()
If Len(Trim(dcGrupo)) = 0 Then
   dcGrupo = "TODOS"
End If
End Sub

Private Function iniciardcGrupo() As Boolean
On Error GoTo sdkjdk

 Set dcGrupo.RowSource = frmCatalogo.dDAoCat.GerarResultSet("select codigo,descricao from grupo where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by descricao")
 dcGrupo.ListField = "descricao"
 dcGrupo.BoundColumn = "codigo"
 
 

iniciardcGrupo = True

Exit Function
sdkjdk:
MsgBox Err.Description
End Function
Private Function iniciardcFornecedor() As Boolean
On Error GoTo sdkjdk

 Set dcFornecedor.RowSource = frmCatalogo.dDAoCat.GerarResultSet("select idunico,nome from fornecedores where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by nome")
 dcFornecedor.ListField = "nome"
 dcFornecedor.BoundColumn = "idunico"
 
 

iniciardcFornecedor = True

Exit Function
sdkjdk:
MsgBox Err.Description
End Function


Private Sub txtPesquisarCodigo_KeyPress(KeyAscii As Integer)
On Error GoTo ashdjsahdjh

If KeyAscii = 13 And IsNumeric(txtPesquisarCodigo) Then
   Dim rstTmp As New ADODB.Recordset
   
   Set rstTmp = dbgProdutos.DataSource
   If rstTmp.RecordCount > 0 Then
      rstTmp.MoveFirst
      rstTmp.Find "codigo=" & txtPesquisarCodigo
      If rstTmp.EOF Then
         MsgBox "Não foi localizado a informação digitada", vbInformation
      End If
   End If
   
End If


Exit Sub
ashdjsahdjh:
MsgBox Err.Description

End Sub

Private Sub txtPesquisarnome_KeyPress(KeyAscii As Integer)
On Error GoTo ashdjsahdjh

If KeyAscii = 13 And Len(Trim(txtPesquisarnome)) > 0 Then
   Dim rstTmp As New ADODB.Recordset
   
   Set rstTmp = dbgProdutos.DataSource
   If rstTmp.RecordCount > 0 Then
      rstTmp.MoveFirst
      rstTmp.Find "nome like '" & txtPesquisarnome & "*'"
      If rstTmp.EOF Then
         MsgBox "Não foi localizado a informação digitada", vbInformation
      End If
   End If
   
End If


Exit Sub
ashdjsahdjh:
MsgBox Err.Description

End Sub
