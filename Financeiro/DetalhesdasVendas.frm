VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form DetalhesdasVendas 
   BackColor       =   &H00DEEBEF&
   Caption         =   "Relatorio Detalhado de Vendas"
   ClientHeight    =   6210
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5715
   Icon            =   "DetalhesdasVendas.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   5715
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DEEBEF&
      Caption         =   "Filtrar Produtos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2430
      Left            =   75
      TabIndex        =   21
      Top             =   2460
      Width           =   5610
      Begin VB.CommandButton cmdBuscarProduto 
         Caption         =   "Pesquisar Produto"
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
         Left            =   150
         TabIndex        =   25
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdLimparLista 
         Caption         =   "Excluir Lista"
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
         Left            =   1965
         TabIndex        =   23
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdExcluirItem 
         Caption         =   "Excluir Item"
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
         Left            =   3765
         TabIndex        =   22
         Top             =   225
         Width           =   1695
      End
      Begin MSDataGridLib.DataGrid dbgProdutos 
         Height          =   1650
         Left            =   150
         TabIndex        =   24
         Top             =   675
         Width           =   5325
         _ExtentX        =   9393
         _ExtentY        =   2910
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
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "codigo"
            Caption         =   "Cód"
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
         BeginProperty Column02 
            DataField       =   "cor"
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
         BeginProperty Column03 
            DataField       =   "tamanho"
            Caption         =   "Tam"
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
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2954,835
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1544,882
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1154,835
            EndProperty
         EndProperty
      End
      Begin VB.Label txtProdutos 
         BorderStyle     =   1  'Fixed Single
         Height          =   330
         Left            =   1020
         TabIndex        =   26
         Top             =   1050
         Width           =   3735
      End
   End
   Begin VB.TextBox txtCodForma 
      Height          =   315
      Left            =   1050
      TabIndex        =   0
      Top             =   150
      Width           =   495
   End
   Begin VB.TextBox txtCodigoCliente 
      Height          =   315
      Left            =   1065
      TabIndex        =   2
      Top             =   630
      Width           =   495
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   750
      Left            =   915
      Picture         =   "DetalhesdasVendas.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   5205
      Width           =   1080
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar - Esc"
      Height          =   750
      Left            =   3690
      Picture         =   "DetalhesdasVendas.frx":2974
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   5205
      Width           =   1080
   End
   Begin Crystal.CrystalReport visao 
      Left            =   4680
      Top             =   810
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "DetalhesDaVenda.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   1050
      TabIndex        =   7
      Top             =   1965
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.TextBox CODVENDEDOR 
      Height          =   315
      Left            =   1080
      TabIndex        =   4
      Top             =   1125
      Width           =   495
   End
   Begin VB.TextBox codproduto 
      Height          =   315
      Left            =   3495
      TabIndex        =   9
      Text            =   "Text2"
      Top             =   5475
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.TextBox codfornreal 
      Height          =   315
      Left            =   4680
      TabIndex        =   10
      Top             =   960
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSDataListLib.DataCombo nomevendedor 
      Height          =   315
      Left            =   1575
      TabIndex        =   5
      Top             =   1125
      Width           =   4065
      _ExtentX        =   7170
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      BoundColumn     =   "codigo"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc parametros 
      Height          =   345
      Left            =   1995
      Top             =   5340
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   609
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from parRelatorios"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   2895
      TabIndex        =   8
      Top             =   1965
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo dcClientes 
      Bindings        =   "DetalhesdasVendas.frx":3576
      Height          =   315
      Left            =   1560
      TabIndex        =   3
      Top             =   630
      Width           =   4065
      _ExtentX        =   7170
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcFormaPagamento 
      Bindings        =   "DetalhesdasVendas.frx":358D
      Height          =   315
      Left            =   1545
      TabIndex        =   1
      Top             =   150
      Width           =   4050
      _ExtentX        =   7144
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcLoja 
      Bindings        =   "DetalhesdasVendas.frx":35A4
      Height          =   315
      Left            =   1065
      TabIndex        =   6
      Top             =   1575
      Width           =   4605
      _ExtentX        =   8123
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      BoundColumn     =   "codigo"
      Text            =   ""
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   495
      Left            =   3840
      TabIndex        =   20
      Top             =   1050
      Width           =   1215
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Loja"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   5
      Left            =   135
      TabIndex        =   19
      Top             =   1605
      Width           =   480
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Formas/Pagto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   4
      Left            =   135
      TabIndex        =   18
      Top             =   210
      Width           =   1200
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   3
      Left            =   135
      TabIndex        =   17
      Top             =   690
      Width           =   600
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   960
      Left            =   90
      TabIndex        =   16
      Top             =   5100
      Width           =   5565
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Até:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   2
      Left            =   2415
      TabIndex        =   13
      Top             =   2025
      Width           =   360
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "De:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   1
      Left            =   150
      TabIndex        =   12
      Top             =   2025
      Width           =   315
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   0
      Left            =   135
      TabIndex        =   11
      Top             =   1185
      Width           =   885
   End
End
Attribute VB_Name = "DetalhesdasVendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cRefaz As String
Dim clListaTodosProduto As New Collection

Private Sub cmdExcluirItem_Click()
On Error GoTo ksjdksj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgProdutos.DataSource

If rstTmp.RecordCount > 0 And rstTmp.AbsolutePosition > 0 Then

   For i = 1 To clListaTodosProduto.Count

    Set pItemProduto = clListaTodosProduto(i)
    If pItemProduto.IG_ChaveUnica = rstTmp.Fields("chaveunica").Value Then
        clListaTodosProduto.Remove (i)
        PopularList
        Exit For
    End If
    
    Next
    
End If



Exit Sub
ksjdksj:
MsgBox Err.Description
End Sub

Private Sub cmdLimparLista_Click()
Set clListaTodosProduto = New Collection
PopularList
End Sub

Private Sub CODVENDEDOR_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   
   nomevendedor.BoundText = CODVENDEDOR
   
   SendKeys "{tab}"
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo dfkjgfkj

parametros.Refresh
  With parametros.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
                    .Delete
                    .MoveNext
          Wend
       End If
          .AddNew
          !codigo = dcLoja.BoundText
          If IsDate(datai) Then
            !dataf = dataf
            !datai = datai
          End If
           
          !PARTEXTO1 = txtCodigoCliente
          !PARTEXTO2 = CODVENDEDOR
          !partextoG = txtCodForma
          
          .Update
       
  End With

Dim sqlWhere  As String
For i = 1 To clListaTodosProduto.Count

    Set pProduto = clListaTodosProduto(i)
    
    sqlWhere = sqlWhere & IIf(Len(Trim(sqlWhere)) > 0, ",", "") & "<" & pProduto.IG_ChaveUnica & ">"
    
    
Next


    LogarRelatorio visao
    
    'visao.SelectionFormula = "{dadosorc.data}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {dadosorc.data}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {dadosorc.loja}=" & Form1.lojaAtual.Recordset!codigo & cComplemento & IIf(txtCodigoCliente <> "0", " and {dadosorc.codcliente}='" & txtCodigoCliente & "'", "") & IIf(IsNumeric(dcFormaPagamento.BoundText), " and {pagtoorc_1.codforma}='" & dcFormaPagamento.BoundText & "'", "") & IIf(CODVENDEDOR <> "0", " and {dadosorc.codvendedor}='" & CODVENDEDOR & "'", "")
    visao.ParameterFields(3) = "@produtos;" & sqlWhere & ";true"
    visao.WindowShowPrintSetupBtn = True
    visao.WindowState = crptMaximized
    visao.Action = 1
    visao.RetrieveDataFiles
     

     Exit Sub
dfkjgfkj:
    MsgBox Err.Description
    Resume Next
End Sub


Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()

End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dataf.SetFocus
End If

End Sub

Private Sub dcClientes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcClientes_LostFocus()
On Error GoTo sdksjk
If Len(Trim(dcClientes)) > 0 Then
    If IsNumeric(dcClientes.BoundText) Then
       txtCodigoCliente = dcClientes.BoundText
    Else
        txtCodigoCliente = ""
    End If
Else
    txtCodigoCliente = "0"
    dcClientes = "TODOS"
End If

Exit Sub
sdksjk:
MsgBox Err.Description
End Sub

Private Sub dcFormaPagamento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcFormaPagamento_LostFocus()
On Error GoTo sdjsk

If IsNumeric(dcFormaPagamento.BoundText) Then
    txtCodForma = dcFormaPagamento.BoundText
Else
    txtCodForma = 0
    dcFormaPagamento = "TODOS"
End If


Exit Sub
sdjsk:
MsgBox Err.Description
End Sub

Private Sub dcLoja_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Activate()
On Error GoTo sdjsk
    nRet = VerificaAcesso("RelCurvaABC")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If

    If cRefaz = "" Then
        Set nomevendedor.RowSource = cnConexaoUniversal.Execute("select * from vendedor where loja=" & Form1.lojaAtual.Recordset!codigo)
        '/vendedor.Refresh
        
    Else
        cRefaz = "S"
    End If
    
    InicializarUI_DCClientes
    
    InicializarUI_DCFormas
    
    InicializarUI_Lojas
    
    txtCodForma.SetFocus
    
    txtProdutos = "<< TODOS OS PRODUTOS >>"
Exit Sub
sdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
AbrirConexaoUniversal True
End Sub

Public Function FuncoesExtras_LocalizarListaProduto(nLoja As Integer, nTabelaDePreco As Integer, cTextoBusca As String, nCodigoFilial As Integer, Optional bNaoCapturarQt As Boolean) As Collection
On Error GoTo DKFJDK

Dim clpProdutoRetorno As New Collection
Dim pProdutoRetorno As New Produto

Set clpProdutoRetorno = faFuncoesExtras.ConsultarListaProdutos(nLoja, cTextoBusca, True, nTabelaDePreco, , , , False, True, nCodigoFilial)

Set FuncoesExtras_LocalizarListaProduto = clpProdutoRetorno

Exit Function
DKFJDK:
MsgBox Err.Description
End Function

Private Sub cmdBuscarProduto_Click()
On Error GoTo skdjskdj

Dim pProduto As New Produto
Dim nQt As Currency
Dim clListaProduto As New Collection
SendKeys "{backspace}"

Set clListaProduto = FuncoesExtras_LocalizarListaProduto( _
RetornaCodigoLojaMatriz, RetornaCodigoTabelaDePreco(cnConexaoUniversal, False), ".", RetornaCodigoFilialPadrao(Form1.lojaAtual.Recordset!codigo))
     
If clListaProduto.Count > 0 Then
    If Not IncluirItemNoGrid(clListaProduto) Then
        MsgBox "Não foi possível incluir o produto no grid", vbExclamation
       Exit Sub
    Else
       PopularList
      'Set clListaProduto = New Collection
      'SendKeys "{right}" + "{right}" + "{right}" + "{right}"
    End If
    
    
    
    
End If





Exit Sub
skdjskdj:
MsgBox Err.Description
End Sub
Sub PopularList()
On Error GoTo skdjskdjk
Dim pProduto As New Produto
Dim sqlWhere As String
Dim sql As String
sql = "select ig.chaveunica, cp.codigo,cp.nome , ig.cor,ig.tamanho from cadproduto cp,itensgradeproduto ig where cp.chaveunica=ig.codigo"
For i = 1 To clListaTodosProduto.Count

    Set pProduto = clListaTodosProduto(i)
    
    sqlWhere = sqlWhere & IIf(Len(Trim(sqlWhere)) > 0, ",", "") & pProduto.IG_ChaveUnica
    
    
Next
If clListaTodosProduto.Count > 0 Then

Set dbgProdutos.DataSource = cnConexaoUniversal.Execute(sql & " and ig.chaveunica in (" & sqlWhere & ")")

Else
Set dbgProdutos.DataSource = cnConexaoUniversal.Execute(sql & " and 1=2")
End If
Exit Sub
skdjskdjk:
MsgBox Err.Description
End Sub

Function localizarProdutoNaLista(pProduto As Produto) As Boolean
On Error GoTo skdjskjd

Dim bAchou As Boolean
Dim pItemProduto As New Produto
For i = 1 To clListaTodosProduto.Count

    Set pItemProduto = clListaTodosProduto(i)
    If pItemProduto.IG_ChaveUnica = pProduto.IG_ChaveUnica Then
        bAchou = True
        Exit For
    End If
    
Next


localizarProdutoNaLista = bAchou

Exit Function
skdjskjd:
MsgBox Err.Description
End Function
Function IncluirItemNoGrid(clpProduto As Collection) As Boolean
On Error GoTo dkfjdkjfk
Dim pProduto As New Produto

For i = 1 To clpProduto.Count
    Set pProduto = clpProduto(i)
    If Not localizarProdutoNaLista(pProduto) Then
        clListaTodosProduto.Add pProduto ', CStr(i)
    End If
    
Next
Set clpProduto = New Collection

IncluirItemNoGrid = True

Exit Function
dkfjdkjfk:
MsgBox Err.Description
Resume Next
End Function



Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
End Sub

Private Sub nomevendedor_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(nomevendedor)) = 0 Or Trim(nomevendedor) = "TODOS" Then
      nomevendedor = "TODOS"
      CODVENDEDOR = 0
      
   Else
      CODVENDEDOR = nomevendedor.BoundText
   End If
   SendKeys "{tab}"
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next

End Sub


Private Sub txtCodForma_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtCodForma_LostFocus()
dcFormaPagamento.BoundText = txtCodForma
End Sub

Private Sub txtCodigoCliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
Function InicializarUI_Lojas() As Boolean
On errror GoTo djskj

Set dcLoja.RowSource = cnConexaoUniversal.Execute("select codigo,nome from lojas")
dcLoja.BoundColumn = "codigo"
dcLoja.ListField = "nome"


InicializarUI_Lojas = True

Exit Function
djskj:
MsgBox Err.Description
End Function


Function InicializarUI_DCClientes() As Boolean
On errror GoTo djskj

Set dcClientes.RowSource = cnConexaoUniversal.Execute("select codigo,nome from clientes where loja=" & Form1.lojaAtual.Recordset!codigo)
dcClientes.BoundColumn = "codigo"
dcClientes.ListField = "nome"


InicializarUI_DCClientes = True
Exit Function
djskj:
MsgBox Err.Description
End Function

Private Sub txtCodigoCliente_LostFocus()
dcClientes.BoundText = txtCodigoCliente
End Sub

Function InicializarUI_DCFormas() As Boolean
On errror GoTo djskj

Set dcFormaPagamento.RowSource = cnConexaoUniversal.Execute("select codigo,descricao from TiposDePagamentos where loja=" & Form1.lojaAtual.Recordset!codigo)
dcFormaPagamento.BoundColumn = "codigo"
dcFormaPagamento.ListField = "descricao"


InicializarUI_DCFormas = True
Exit Function
djskj:
MsgBox Err.Description
End Function

