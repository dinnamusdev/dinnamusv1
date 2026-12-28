VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmEtiquetaCliente 
   Caption         =   "Etiqueta de Clientes"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7005
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   ScaleHeight     =   8490
   ScaleWidth      =   7005
   StartUpPosition =   3  'Windows Default
   Begin Crystal.CrystalReport Etiquetas 
      Left            =   3075
      Top             =   7965
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "etiquetacliente2.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Fechar"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   270
      TabIndex        =   8
      Top             =   7425
      Width           =   1755
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Visualizar Etiquetas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   5070
      TabIndex        =   9
      Top             =   7425
      Width           =   1755
   End
   Begin VB.Frame Frame2 
      Caption         =   "Clientes Selecionados p/ Impressão das Etiquetas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2835
      Left            =   120
      TabIndex        =   13
      Top             =   4290
      Width           =   6780
      Begin VB.CommandButton Command7 
         Caption         =   "Limpar T&odos"
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   1905
         TabIndex        =   15
         Top             =   2205
         Width           =   1755
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Limpar &Item"
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   150
         TabIndex        =   14
         Top             =   2205
         Width           =   1755
      End
      Begin MSDataGridLib.DataGrid dbgSelecionados 
         Height          =   1845
         Left            =   165
         TabIndex        =   7
         Top             =   300
         Width           =   6435
         _ExtentX        =   11351
         _ExtentY        =   3254
         _Version        =   393216
         Appearance      =   0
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
            DataField       =   "Codigo"
            Caption         =   "Codigo"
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
            DataField       =   "Nome"
            Caption         =   "Nome"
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
            DataField       =   "QT"
            Caption         =   "Qt"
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
               ColumnWidth     =   945,071
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4124,977
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   854,929
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Lista de Clientes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4080
      Left            =   120
      TabIndex        =   10
      Top             =   120
      Width           =   6765
      Begin VB.CommandButton Command5 
         Caption         =   "Selecionar &Todos"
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
         Left            =   1920
         TabIndex        =   6
         Top             =   3660
         Width           =   1725
      End
      Begin VB.CommandButton Command4 
         Caption         =   "&Selecionar"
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
         Left            =   210
         TabIndex        =   5
         Top             =   3660
         Width           =   1725
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         Caption         =   "OK"
         Height          =   315
         Left            =   5430
         TabIndex        =   3
         Top             =   1035
         Width           =   960
      End
      Begin VB.TextBox txtProcurar 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2610
         TabIndex        =   2
         Top             =   1035
         Width           =   2805
      End
      Begin VB.ComboBox cbOpBusca 
         Appearance      =   0  'Flat
         Height          =   315
         ItemData        =   "frmEtiquetaCliente.frx":0000
         Left            =   1365
         List            =   "frmEtiquetaCliente.frx":000A
         TabIndex        =   1
         Top             =   1035
         Width           =   1260
      End
      Begin MSDataGridLib.DataGrid dbgListaClientes 
         Height          =   2040
         Left            =   165
         TabIndex        =   4
         Top             =   1500
         Width           =   6435
         _ExtentX        =   11351
         _ExtentY        =   3598
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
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
         Caption         =   "Listagem de Clientes"
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "Codigo"
            Caption         =   "Codigo"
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
            DataField       =   "Nome"
            Caption         =   "Nome"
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
               ColumnWidth     =   945,071
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4740,095
            EndProperty
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcStatus 
         Height          =   315
         Left            =   1395
         TabIndex        =   0
         Top             =   285
         Width           =   4080
         _ExtentX        =   7197
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
      End
      Begin VB.Label Label2 
         Caption         =   "Localizar"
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
         Left            =   195
         TabIndex        =   12
         Top             =   1095
         Width           =   1410
      End
      Begin VB.Label Label1 
         Caption         =   "Filtrar Status"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   195
         TabIndex        =   11
         Top             =   360
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmEtiquetaCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private ddaoDinnamus As New DAO_DinnamuS.conexao
Private rstListaEtiquetas As New ADODB.Recordset
Private nIdDadosEtiquetas As Long


Private Sub Command1_Click()
If Len(Trim(txtProcurar)) > 0 Then
    If BuscarCliente(cbOpBusca, txtProcurar) Then
       dbgListaClientes.SetFocus
    Else
       MsgBox "Informação digitada não localizada !!!", vbInformation
    End If
End If
End Sub

Private Sub Command2_Click()
On Error GoTo skdjsk

LogarRelatorio Etiquetas
Etiquetas.SelectionFormula = "{DadosEtiquetasClientes.id}=" & nIdDadosEtiquetas & " and {Clientes.Loja} in [" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!codigo, ddaoDinnamus.GetObjetoConexao.ConnectionString) & "]"
Etiquetas.Action = 1


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Command3_Click()
Unload Me
End Sub

Private Sub Command4_Click()
On Error GoTo skdjsk


    Dim nQt As Integer
    nQt = SolicitarQuantidades()
    If nQt > 0 And IsNumeric(dbgListaClientes.Columns(0).Text) Then
       If Not InserirRegistroEtiquetas(nQt, dbgListaClientes.Columns(0).Text) Then
         MsgBox "Não foi possível inserir as etiquetas", vbInformation
       Else
          Inicializa_UI_GridSelecionados
          dbgListaClientes.SetFocus
       End If
    End If
 
Exit Sub
skdjsk:
MsgBox Err.Description
Resume Next
End Sub
Function SolicitarQuantidades() As Integer
On Error GoTo skdjsk

Dim cQt As String

cQt = InputBox("Digite a quantidade de etiquetas desejada :", "Quantidade de Etiqueta", 1)

If IsNumeric(cQt) Then SolicitarQuantidades = Val(cQt)

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Sub Command5_Click()
On Error GoTo skjdksj



Dim cStringCaption As String

Dim nQt As Integer

cStringCaption = Me.Caption
nQt = SolicitarQuantidades()

If MsgBox("Confirma a geração das etiquetas para todos os clientes ?", vbInformation + vbYesNo) = vbNo Then Exit Sub

If nQt > 0 And IsNumeric(dbgListaClientes.Columns(0).Text) Then
    Dim rstTmp As New ADODB.Recordset
    
    Set rstTmp = dbgListaClientes.DataSource
    
    With rstTmp
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                      Me.Caption = "Etiqueta de Cliente - Processando Etiqueta do Cliente:" & !nome & " ....Aguarde"
                      InserirRegistroEtiquetas nQt, rstTmp!codigo
                      .MoveNext
            Wend
         End If
    End With
    Inicializa_UI_GridSelecionados
    dbgListaClientes.SetFocus
End If

Me.Caption = cStringCaption
    
Exit Sub
skjdksj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command6_Click()
On Error GoTo asjkak



If IsNumeric(dbgSelecionados.Columns(0).Text) Then
   If MsgBox("Confirma a exclusão do item selecionado ?", vbInformation + vbYesNo) = vbYes Then
        If ExcluirItem(dbgSelecionados.Columns(0).Text) Then
           Inicializa_UI_GridSelecionados
           MsgBox "Registro excluido com sucesso !!!", vbInformation
        Else
           MsgBox "Não foi possível excluir o registro !!!", vbInformation
        End If
   End If
End If


Exit Sub

asjkak:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command7_Click()
On Error GoTo asjkak



If IsNumeric(dbgSelecionados.Columns(0).Text) Then
   If MsgBox("Confirma a exclusão dos itens ?", vbInformation + vbYesNo) = vbYes Then
        If ExcluirTodosItem(dbgSelecionados.Columns(0).Text) Then
           Inicializa_UI_GridSelecionados
           MsgBox "Registros excluidos com sucesso !!!", vbInformation
        Else
           MsgBox "Não foi possível excluir os registros !!!", vbInformation
        End If
   End If
End If


Exit Sub

asjkak:
MsgBox Err.Description
End Sub

Private Sub dbgListaClientes_HeadClick(ByVal ColIndex As Integer)

If IsNumeric(dcStatus.BoundText) Then
  If Not Inicializa_UI_GridClientes(dcStatus.BoundText, IIf(ColIndex = 0, "Codigo", "Nome")) Then Exit Sub
End If


End Sub

Private Sub dcStatus_Change()

If IsNumeric(dcStatus.BoundText) Then
  If Not Inicializa_UI_GridClientes(dcStatus.BoundText, "Nome") Then Exit Sub
End If

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
        ddaoDinnamus.AbrirConexaoUniversal True
        nIdDadosEtiquetas = 0
        If Not Inicializa_UI() Then Unload Me
End Sub



Private Sub Form_Unload(Cancel As Integer)
        ddaoDinnamus.FechaConexaoUniversal , True
End Sub




Function Inicializa_UI() As Boolean
 
 If Not Inicializa_UI_CbStatus() Then Exit Function

Inicializa_UI = True
End Function


Function Inicializa_UI_CbStatus() As Boolean
On Error GoTo dkjsdkjs


dcStatus.ListField = "descricao"
dcStatus.BoundColumn = "Codigo"


Set dcStatus.RowSource = ddaoDinnamus.GerarResultSet("SELECT codigo, descricao From tabelastatus UNION SELECT 0,'< TODOS OS STATUS>' ")



Inicializa_UI_CbStatus = True

Exit Function
dkjsdkjs:
MsgBox Err.Description

End Function

Function Inicializa_UI_GridClientes(nStatus As Integer, cOrdem As String) As Boolean
On Error GoTo skdjsk


Set dbgListaClientes.DataSource = ddaoDinnamus.GerarResultSet("select DISTINCT c.codigo,c.nome from clientes c left outer join Status s on S.Codigo =C.idunico where c.loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!codigo, ddaoDinnamus.GetObjetoConexao.ConnectionString) & ") " & IIf(nStatus <> 0, " and s.codstatus=" & nStatus, "") & " order by c." & cOrdem)



Inicializa_UI_GridClientes = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Function BuscarCliente(cTipoBusca As String, cTexto As String) As Boolean
On Error GoTo kdjskdjs

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgListaClientes.DataSource

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        If cTipoBusca = "Nome" Then
           .Find (cTipoBusca & " like '" & cTexto & "*'")
        Else
           .Find (cTipoBusca & " ='" & cTexto & "'")
        End If
        If Not .EOF Then
            BuscarCliente = True
        End If
     End If
End With



Exit Function
kdjskdjs:
MsgBox Err.Description

End Function

Function InserirRegistroEtiquetas(nQtEtiquetas As Integer, nCodigoCliente As Long) As Boolean
On Error GoTo ksjdskjk

ddaoDinnamus.IniciarTransaction

    
If InserirRegistroEtiquetas_SQL(nQtEtiquetas, nCodigoCliente) Then
    ddaoDinnamus.GravarTransacao
Else
    ddaoDinnamus.DefazerTransacao
End If


InserirRegistroEtiquetas = True
Exit Function
ksjdskjk:
MsgBox Err.Description

End Function

Function InserirRegistroEtiquetas_SQL(nQtEtiquetas As Integer, nCodigoCliente As Long) As Boolean
On Error GoTo ksjdskjk

 

If nIdDadosEtiquetas = 0 Then
   rstListaEtiquetas.Open "select * from DadosEtiquetasClientes where 1>2", ddaoDinnamus.GetObjetoConexao, adOpenDynamic, adLockBatchOptimistic
   With rstListaEtiquetas
         .AddNew
         !Data = Date
         .UpdateBatch adAffectAllChapters
    End With
    nIdDadosEtiquetas = rstListaEtiquetas!id
End If



For i = 1 To nQtEtiquetas
    ddaoDinnamus.ExecutaSQL ("INSERT INTO ItensEtiquetaCliente (fkIdDadosEtiq, CodigoCliente)" & _
                            "VALUES     (" & nIdDadosEtiquetas & "," & nCodigoCliente & ")")
Next

InserirRegistroEtiquetas_SQL = True
Exit Function
ksjdskjk:
MsgBox Err.Description

End Function

Function Inicializa_UI_GridSelecionados() As Boolean
On Error GoTo kdjskdjk
Dim rstTmp As ADODB.Recordset
Set rstTmp = ddaoDinnamus.GerarResultSet("select c.codigo,c.nome , count(iec.id) QT from Clientes c " & _
                                                        "Inner join ItensEtiquetaCliente iec " & _
                                                        "on Iec.CodigoCliente=c.codigo " & _
                                                        "where iec.fkIdDadosEtiq=" & nIdDadosEtiquetas & "  and c.loja in(" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!codigo, ddaoDinnamus.GetObjetoConexao.ConnectionString) & ") " & _
                                                        " group by c.codigo,c.nome ")



Set dbgSelecionados.DataSource = rstTmp

Inicializa_UI_GridSelecionados = True
Exit Function
kdjskdjk:
MsgBox Err.Description

End Function

Function ExcluirItem(nCodigoCliente As Long) As Boolean
On Error GoTo skdjsh


ExcluirItem = ddaoDinnamus.ExecutaSQL("delete from ItensEtiquetaCliente where fkIdDadosEtiq=" & nIdDadosEtiquetas & " and CodigoCliente=" & nCodigoCliente)
   
 

Exit Function
skdjsh:
MsgBox Err.Description
End Function

Function ExcluirTodosItem(nCodigoCliente As Long) As Boolean
On Error GoTo skdjsh


ExcluirTodosItem = ddaoDinnamus.ExecutaSQL("delete from ItensEtiquetaCliente where fkIdDadosEtiq=" & nIdDadosEtiquetas)
   
 

Exit Function
skdjsh:
MsgBox Err.Description
End Function

