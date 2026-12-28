VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmRefAdicional 
   Caption         =   "Refencias Adicionais"
   ClientHeight    =   1845
   ClientLeft      =   1845
   ClientTop       =   1905
   ClientWidth     =   8220
   LinkTopic       =   "Form1"
   ScaleHeight     =   1845
   ScaleWidth      =   8220
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame1 
      Caption         =   "Referencia:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   8055
      Begin VB.CommandButton btnDescricao 
         Caption         =   "&Gerar Descrição"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   0
         Left            =   6960
         TabIndex        =   6
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton btnAdicionar 
         Caption         =   "&Adicionar"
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
         Left            =   3960
         TabIndex        =   5
         Top             =   1200
         Width           =   1095
      End
      Begin VB.CommandButton btnRemover 
         Caption         =   "&Remover"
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
         Left            =   5280
         TabIndex        =   3
         Top             =   1200
         Width           =   1095
      End
      Begin MSDataGridLib.DataGrid dbgReferencia 
         Height          =   855
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   7815
         _ExtentX        =   13785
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
         BeginProperty Column01 
            DataField       =   "Codigo"
            Caption         =   "Código Busca"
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
      Begin MSDataListLib.DataCombo dcDescricao 
         Height          =   315
         Left            =   1080
         TabIndex        =   4
         Top             =   1200
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Descrição:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   2
         Top             =   1200
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmRefAdicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nChaveunica As Long
Public DDaoDinnamus As New DAO_DinnamuS.Conexao
Private DuiDinnamusUi As New DinnamuS_UI.UI_CRUD

Private Sub btnAdicionar_Click()
On Error GoTo TratamentoDeErro
    'cria uma variavel para armazenar a referencia adicional
    Dim cCodigoBusca As String
    'abre uma caixa de dialogo onde o usuario pode digitar a referencia adicional e armazena na variavel
    cCodigoBusca = InputBox("Digite o código de busca", "Inclusão de Referencia Adicional")
    'retira os espaços em branco, conta o numero de caracteres se igual a 0 sai da função
    If Len(Trim(cCodigoBusca)) = 0 Then Exit Sub
    'passa o codigo adicional para função se o retorno for verdadeiro e porque a descrição ja existe então sai da função
    If Busca_DescricaoAdicional(cCodigoBusca) Then Exit Sub
    'inseri os registros nas tabelas se o retorno for verdadeiro a visa o usuario e arualiza o gride
    If DDaoDinnamus.ExecutaSQL("insert into itensgradeproduto_busca_extra (codigo_grade, CodigoDescBuscaExtra, Codigo) values (" & nChaveunica & ", " & dcDescricao.BoundText & ", " & cCodigoBusca & ")") Then
         MsgBox "Operação realizada com sucesso"
         'chama a função para atualizar o gride passndo como parametro a chave unica
         ui_PreencheGride nChaveunica
    Else
         MsgBox "Não foi possivel realizar a operação solicitada"
    End If
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub

Private Sub btnDescricao_Click(Index As Integer)
    frmDescricao.Show 1
End Sub

Private Sub btnFechar_Click(Index As Integer)
    Unload Me
End Sub

Private Sub btnRemover_Click()
On Error GoTo TratamentoDeErros
       Dim rstTmp As New ADODB.Recordset
       Set rstTmp = dbgReferencia.DataSource
       If rstTmp.AbsolutePosition > 0 Then
           If MsgBox("Confirma a exclusão do registro ?", vbYesNo + vbInformation) = vbYes Then
                If DDaoDinnamus.ExecutaSQL("delete from itensgradeproduto_busca_extra where Codigo='" & dbgReferencia.Columns(1) & "'") Then
                     'chama a função para atualizar o gride passndo como parametro a chave unica
                     ui_PreencheGride nChaveunica
                     MsgBox "Operação realizada com sucesso", vbInformation
                Else
                     MsgBox "Não foi possivel realizar a operação solicitada", vbExclamation
                End If
           End If
        Else
            MsgBox "Não ha mais registro para serem apagados!!!", vbInformation
        End If
Exit Sub
TratamentoDeErros:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo TratamentoDeErro
    'abri conexão
    DDaoDinnamus.AbrirConexaoUniversal True

    nChaveunica = 20425
    'preenche o data combo descricao
    UI_PreecheComboDescricao
    'preenche o data gride Referencia
    ui_PreencheGride nChaveunica
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub

Function UI_PreecheComboDescricao() As Boolean
On Error GoTo TratamentoDeErro
    'Retorna o conjunto de registro da tabela
    Set dcDescricao.RowSource = DDaoDinnamus.GerarResultSet("select * from itensgradeproduto_busca_extra_descricao order by descricao")
    'lista as opições para os usuaros
    dcDescricao.ListField = "descricao"
    'indece para controle interno
    dcDescricao.BoundColumn = "CodigoDescBuscaExtra"
    'indica que a função foi completado com sucesso
    UI_PreecheComboDescricao = True
Exit Function
TratamentoDeErro:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
    'fecha conecção com o banco
    DDaoDinnamus.FechaConexaoUniversal , True
End Sub

Function ui_PreencheGride(nChevaUnica As Long) As Boolean
On Error GoTo TratamentoDeErro
    'Retorna o conjunto de registro da tabela
    Set dbgReferencia.DataSource = DDaoDinnamus.GerarResultSet( _
    "SELECT     itensgradeproduto_busca_extra_descricao.Descricao, Itensgradeproduto_busca_extra.Codigo " & _
    "FROM         Itensgradeproduto_busca_extra LEFT OUTER JOIN " & _
    "                      itensgradeproduto_busca_extra_descricao ON " & _
    "                      Itensgradeproduto_busca_extra.CodigoDescBuscaExtra = itensgradeproduto_busca_extra_descricao.CodigoDescBuscaExtra " & _
    "WHERE Itensgradeproduto_busca_extra.codigo_grade=" & nChaveunica)
    
    'retorna verdadeiro se encontrar um registro vinculado com a chave unica
    ui_PreencheGride = True
Exit Function
TratamentoDeErro:
MsgBox Err.Description
End Function

Function Busca_DescricaoAdicional(cCodigoBusca As String) As Boolean
On Error GoTo TratamentoDeErro
    'cria um recordset temporaio
    Dim rstTmp As New ADODB.Recordset
    'atribui no recordset temporaio o conteudo do data source do data gride
    Set rstTmp = DDaoDinnamus.GerarResultSet("select 1 from Itensgradeproduto_busca_extra where codigo= " & cCodigoBusca)
    'bloco de comandos
    With rstTmp
        'se existir um registro
         If .RecordCount > 0 Then
               MsgBox "Código já inserido no cadastro", vbInformation
               'retorna verdadeiro pois ja existe um codigo cadastrado
               Busca_DescricaoAdicional = True
         End If
    End With
Exit Function
TratamentoDeErro:
MsgBox Err.Description
End Function

