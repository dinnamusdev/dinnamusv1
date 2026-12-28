VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmDescricao 
   Caption         =   "Descrição Referencia"
   ClientHeight    =   2220
   ClientLeft      =   2610
   ClientTop       =   2805
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   5985
   Begin VB.Frame Frame2 
      Caption         =   "Busca"
      Height          =   735
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   5775
      Begin VB.TextBox txtBuscaIten 
         Height          =   375
         Left            =   1680
         TabIndex        =   7
         Top             =   240
         Width           =   2895
      End
      Begin VB.CommandButton btnLocalizar 
         Caption         =   "Localizar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4680
         TabIndex        =   5
         Top             =   240
         Width           =   975
      End
      Begin MSDataListLib.DataCombo dcItensBusca 
         Height          =   315
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
   End
   Begin MSDataGridLib.DataGrid dbgDescricaoReferencia 
      Height          =   855
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   1508
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "CodigoDescBuscaExtra"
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
         DataField       =   "Descricao"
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   -600
      TabIndex        =   0
      Top             =   1680
      Width           =   7455
      Begin VB.CommandButton btnApagar 
         Caption         =   "&Apagar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3000
         TabIndex        =   9
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnFechar 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4200
         TabIndex        =   8
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnEditar 
         Caption         =   "&Editar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1800
         TabIndex        =   2
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnNovo 
         Caption         =   "&Novo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   720
         TabIndex        =   1
         Top             =   120
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmDescricao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'chdir "D:\RefAdicional" caminho da aplicação
'ChDrive "D:\RefAdicional" caminho da aplicação

'vincula as bibliotecas Dao_DuinnamuS e a DinnamuS_UI
Public DDaoDinnamus As New DAO_DinnamuS.Conexao
Private DuiDinnamusUi As New DinnamuS_UI.UI_CRUD

Private Sub btnApagar_Click()
On Error GoTo TratamentoDeErro
    'se o for numerioco o pampo pode ser apagado
    If IsNumeric(dbgDescricaoReferencia.Columns(0)) Then
        'PERGUNTA PARA O USUARIO SE ELE QUE REAUMENTE ESCLUIR O REGISTRO
        If MsgBox("CONFIRMA A EXCLUSÃO ?", vbYesNo) = vbYes Then
           'QUERE DE ESCLUSÃO DOS REGISTO
            If DDaoDinnamus.ExecutaSQL("DELETE FROM  itensgradeproduto_busca_extra_descricao WHERE CodigoDescBuscaExtra=" & dbgDescricaoReferencia.Columns(0)) Then
               'CHAMA A FUNÇÃO btnLocalizar_Click PARA ATUALIZAR O GRIDE
               btnLocalizar_Click
               MsgBox "REGISTRO EXCLUIR COM SUCESSO!!!"
            Else
               MsgBox "NAO FOI POSSIVEL EXCLUIR O REGISTRO!!!"
            End If
        End If
    Else
        MsgBox "Não existe registros par serem apagados!!!"
    End If
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub

Private Sub btnEditar_Click()
On Error GoTo TratamentoDeErro
    'ATRIBUI A VARIAVEL NCODIGODESCRICAO O COMTEUDO DO CAMPO COLUMNS(0) DO COMPONETE dbgDescricaoReferencia
    frmIncluirDesc.nCodigoDescricao = dbgDescricaoReferencia.Columns(0)
    'CHAMA O FORME frmIncluirDesc
    frmIncluirDesc.Show 1
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub

Private Sub btnFechar_Click()
    'descarega o formulario
    Unload Me
End Sub

Public Sub btnLocalizar_Click()
On Error GoTo TratamentoDeErro
    'Valida compo passado como parametro
    If Not DuiDinnamusUi.UI_ValidaCampoBusca(dcItensBusca.BoundText, txtBuscaIten, dcItensBusca.RowSource) Then
       MsgBox "Informação digitada inconsistente !!!!", vbInformation
       Exit Sub
    End If

    'cria uma variavel para armazenar o retorno do da queri sql
    Dim cStringSQL As String
    'cria uma variavel para armazenar o retorno do rusultSet
    Dim rstTmp As New ADODB.Recordset
    'gera a queri sql
    cStringSQL = DuiDinnamusUi.UI_LocalizaTexto("itensgradeproduto_busca_extra_descricao", dcItensBusca.BoundText, txtBuscaIten, dcItensBusca.RowSource)
    'converte o resutado da busca sql que e um texto em um resultset
    Set rstTmp = DDaoDinnamus.GerarResultSet(cStringSQL)
    'preenche o componete data gride Descirção Referencia
    Set dbgDescricaoReferencia.DataSource = rstTmp
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub

Private Sub btnNovo_Click()
    'carega um novo formulario
    frmIncluirDesc.nCodigoDescricao = 0
    'CHAMA O FORMULARIO frmIncluirDesc
    frmIncluirDesc.Show 1
End Sub

Private Sub Form_Load()
On Error GoTo TratamentoDeErro
    'abri conexão
    DDaoDinnamus.AbrirConexaoUniversal True
    'preenche o combo
    Set dcItensBusca.RowSource = DDaoDinnamus.GerarResultSet(DuiDinnamusUi.UI_PreecheComboBusca("itensgradeproduto_busca_extra_descricao"))
    'nome do campo para busca
    dcItensBusca.BoundColumn = "Name"
    'nome do campo para visualização do usuario
    dcItensBusca.ListField = "Descricao"
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'fecha conecção com o banco
    DDaoDinnamus.FechaConexaoUniversal , True
End Sub
