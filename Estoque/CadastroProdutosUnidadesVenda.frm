VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form CadastroProdutosUnidadesVenda 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Unidades de venda"
   ClientHeight    =   5055
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4560
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5055
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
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
      Height          =   2430
      Left            =   60
      TabIndex        =   10
      Top             =   1785
      Width           =   4410
      Begin MSDataGridLib.DataGrid dbgPrecos 
         Height          =   1830
         Left            =   120
         TabIndex        =   3
         Top             =   315
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   3228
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
            DataField       =   "tabela"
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
            DataField       =   "valor"
            Caption         =   "Preço"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "###,##0.00"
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
               Locked          =   -1  'True
               ColumnWidth     =   2160
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1305,071
            EndProperty
         EndProperty
      End
   End
   Begin VB.CommandButton cmdIncluirOpcaoVEnda 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1680
      TabIndex        =   4
      Top             =   4515
      Width           =   990
   End
   Begin VB.Frame Frame22 
      Caption         =   "Adicionar Unidade Venda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1665
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   4485
      Begin VB.TextBox txtCodigoBarraForn 
         Height          =   300
         Left            =   1485
         TabIndex        =   2
         Top             =   1155
         Width           =   1890
      End
      Begin VB.TextBox txtQt 
         Height          =   300
         Left            =   1470
         TabIndex        =   1
         Top             =   705
         Width           =   1890
      End
      Begin VB.CommandButton cmdAddUnidade 
         Caption         =   "+"
         Height          =   285
         Left            =   3495
         TabIndex        =   6
         Top             =   270
         Width           =   330
      End
      Begin MSDataListLib.DataCombo dcUnidade 
         Height          =   315
         Left            =   1485
         TabIndex        =   0
         Top             =   270
         Width           =   1980
         _ExtentX        =   3493
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.Label Label1 
         Caption         =   "Codigo Barra Forn"
         Height          =   240
         Left            =   60
         TabIndex        =   9
         Top             =   1215
         Width           =   1335
      End
      Begin VB.Label Label23 
         Caption         =   "Quantidade"
         Height          =   240
         Left            =   60
         TabIndex        =   8
         Top             =   735
         Width           =   840
      End
      Begin VB.Label Label22 
         Caption         =   "Unidade"
         Height          =   240
         Left            =   60
         TabIndex        =   7
         Top             =   315
         Width           =   855
      End
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   600
      Left            =   60
      TabIndex        =   11
      Top             =   4380
      Width           =   4410
   End
End
Attribute VB_Name = "CadastroProdutosUnidadesVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public modoTrabalho As String
Private rstTabela As ADODB.Recordset
Public CodigoProdutoUnidadeID As Long

Public CodigoProdutoUnidade As Long
Function MontarRstTabelas()
On Error GoTo skjskj

Set rstTabela = New ADODB.Recordset
rstTabela.Fields.Append "Tabela", adVarChar, 100
rstTabela.Fields.Append "Valor", adCurrency, 100
rstTabela.Fields.Append "tp_chaveunica", adBigInt, 100
rstTabela.Fields.Append "itp_chaveunica", adBigInt, 100
rstTabela.Open , , adOpenKeyset, adLockOptimistic

Dim rstTabelasDePreco As ADODB.Recordset
If modoTrabalho = "Incluir" Then
    Set rstTabelasDePreco = listarTabelas()
    rstTabelasDePreco.MoveFirst

    While Not rstTabelasDePreco.EOF
            
        rstTabela.AddNew
        rstTabela.Fields("tp_chaveunica").Value = rstTabelasDePreco.Fields("chaveunica").Value
        rstTabela.Fields("tabela").Value = rstTabelasDePreco.Fields("descricao").Value
        rstTabela.UpdateBatch adAffectAll
    
        rstTabelasDePreco.MoveNext
    Wend
Else

   Set rstTabelasDePreco = listarPrecosUnidades(CodigoProdutoUnidadeID)
   While Not rstTabelasDePreco.EOF
            
        rstTabela.AddNew
        
        rstTabela.Fields("tabela").Value = rstTabelasDePreco.Fields("descricao").Value
        rstTabela.Fields("valor").Value = rstTabelasDePreco.Fields("precovenda").Value
        rstTabela.Fields("tp_chaveunica").Value = rstTabelasDePreco.Fields("tp_chaveunica").Value
        rstTabela.Fields("itp_chaveunica").Value = rstTabelasDePreco.Fields("chaveunica").Value
        rstTabela.UpdateBatch adAffectAll
    
        rstTabelasDePreco.MoveNext
    Wend
End If

Exit Function
skjskj:
MsgBox Err.Description
End Function
Function listarPrecosUnidades(CodigoProdutoUnidade As Long) As ADODB.Recordset
On Error GoTo sdksjk

'Dim rstTmp As New ADODB.Recordset

Set listarPrecosUnidades = CadastroProdutos.ddaoDinnamus.GerarResultSet("select tp.chaveunica tp_chaveunica ,tp.descricao, itp.* from itenstabelapreco itp, tabeladepreco tp where tp.chaveunica=itp.codigo and itp.codigoitem=" & CodigoProdutoUnidade)


Exit Function
sdksjk:
MsgBox Err.Description
End Function

Function listarTabelas() As ADODB.Recordset
On Error GoTo sdksjk

'Dim rstTmp As New ADODB.Recordset

Set listarTabelas = CadastroProdutos.ddaoDinnamus.GerarResultSet("select chaveunica,codigo,descricao from tabeladepreco")


Exit Function
sdksjk:
MsgBox Err.Description
End Function


Function UI_DataCombo_dcUnidades() As Boolean
On Error GoTo kdjskdjsk

Set dcUnidade.RowSource = CadastroProdutos.ddaoDinnamus.GerarResultSet("select * from cadproduto_unidades")
dcUnidade.ListField = "unidade"
dcUnidade.BoundColumn = "codigo"
dcUnidade.Refresh

UI_DataCombo_dcUnidades = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function pesquisarCodigoNosUnidadeDeVenda(codigobarra As String, id As Long) As ADODB.Recordset
On Error GoTo asdksaj

Dim rst As New ADODB.Recordset

Set rst = CadastroProdutos.ddaoDinnamus.GerarResultSet("select cp.codigo,cp.nome,cpu.unidade,cpuv.id " & _
 "from   cadproduto cp," & _
"    itensgradeproduto ig, " & _
"    cadproduto_unidadesvenda cpuv, " & _
"    cadproduto_unidades cpu " & _
"    where cp.chaveunica=ig.codigo and " & _
"        ig.chaveunica=cpuv.codigoproduto and " & _
"            cpuv.unidade = cpu.codigo and " & _
"        cpuv.codigobarra='" & codigobarra & "' and cpuv.id<>" & id)
        

Set pesquisarCodigoNosUnidadeDeVenda = rst
asdksaj:

Exit Function
MsgBox Err.Description
End Function



Private Sub cmdIncluirOpcaoVEnda_Click()
On Error GoTo kdjsk
If CadastroProdutos.tabeladegrades.Recordset.AbsolutePosition <= 0 Then Exit Sub

If Not IsNumeric(txtQt) Then
    MsgBox "Informe uma quantidade valida", vbExclamation
    Exit Sub
End If

If CInt(txtQt) <= 0 Then
    MsgBox "Informe um valor maior que 0(zero)", vbExclamation
    Exit Sub
End If

If Len(Trim(dcUnidade.BoundText)) <= 0 Then
    MsgBox "Informe uma unidade de venda", vbExclamation
    Exit Sub
End If
If Len(Trim(txtCodigoBarraForn)) > 0 And Len(Trim(txtCodigoBarraForn)) <= 20 Then
    
    Dim clListaProduto As New Collection
    Dim nCodigoLojaMatriz As Integer
    Dim nCodigoTabelaPreco As Integer
    nCodigoLojaMatriz = RetornaCodigoLojaMatriz
    nCodigoTabelaPreco = RetornaCodigoTabelaDePreco(CadastroProdutos.ddaoDinnamus.GetObjetoConexao, True)
    
    Set clListaProduto = FuncoesExtras_LocalizarListaProduto(nCodigoLojaMatriz, nCodigoTabelaPreco, CStr(txtCodigoBarraForn), RetornaCodigoFilialPadrao(nCodigoLojaMatriz))
            
    If clListaProduto.Count > 0 Then
        Dim pProduto As New Produto
        Set pProduto = clListaProduto(1)
        MsgBox "O codigo de barra informado já está sendo utilizado no produto[" & pProduto.CP_Codigo & " - " & pProduto.CP_Nome & "]", vbExclamation, "Codigo barra não disponível"
        Exit Sub
    End If

    Dim rstPesquisarNasUnidades As New ADODB.Recordset
    
    Set rstPesquisarNasUnidades = pesquisarCodigoNosUnidadeDeVenda(txtCodigoBarraForn, CodigoProdutoUnidadeID)
    
    If rstPesquisarNasUnidades.RecordCount > 0 Then
             MsgBox "O codigo de barra informado já está sendo utilizado no produto[" & _
             rstPesquisarNasUnidades.Fields("codigo").Value & " - " & rstPesquisarNasUnidades.Fields("nome").Value & _
             " - " & rstPesquisarNasUnidades.Fields("unidade").Value & "]", vbExclamation, "Codigo barra não disponível"
          Exit Sub
       
    End If
    


Else
    MsgBox "Codigo de barra inválido . Tamanho [1-20]"
    Exit Sub
End If

If modoTrabalho = "Incluir" Then
    If MsgBox("Confirma a inclusão da opção de venda?", vbQuestion + vbYesNo) = vbYes Then
        If CadastroProdutos.ddaoDinnamus.GerarResultSet("select 1 from cadproduto_UnidadesVenda where codigoproduto=" & CadastroProdutos.tabeladegrades.Recordset.Fields("Chaveunica") & " and unidade=" & dcUnidade.BoundText & " and quantidade=" & txtQt).RecordCount > 0 Then
            MsgBox "A opção de venda já foi incluida anteriormente", vbExclamation
        Else
            If Incluir() Then
                MsgBox "Unidade de venda incluida com sucesso", vbInformation
                CadastroProdutos.UI_Grid_UnidadesDeVenda CadastroProdutos.tabeladegrades.Recordset.Fields("Chaveunica").Value
                Unload Me
            Else
                MsgBox "Não foi possível incluir a unidade de venda", vbExclamation
            End If
        End If
    End If
Else
  If MsgBox("Confirma a edição da opção de venda?", vbQuestion + vbYesNo) = vbYes Then
       If Editar() Then
            MsgBox "Unidade de venda editada com sucesso", vbInformation
            CadastroProdutos.UI_Grid_UnidadesDeVenda CadastroProdutos.tabeladegrades.Recordset.Fields("Chaveunica").Value
            Unload Me
        Else
            MsgBox "Não foi possível editar a unidade de venda", vbExclamation
        End If
  End If
End If


Exit Sub
kdjsk:
MsgBox Err.Description
End Sub
Function Editar() As Boolean
On Error GoTo sdjskajdksa

CadastroProdutos.ddaoDinnamus.IniciarTransaction

If Editar_Acao Then
   CadastroProdutos.ddaoDinnamus.GravarTransacao
   Editar = True
Else
    CadastroProdutos.ddaoDinnamus.DefazerTransacao
End If

Exit Function
sdjskajdksa:
MsgBox Err.Description

End Function


Function Incluir() As Boolean
On Error GoTo sdjskajdksa

CadastroProdutos.ddaoDinnamus.IniciarTransaction

If Incluir_Acao() Then
   CadastroProdutos.ddaoDinnamus.GravarTransacao
   Incluir = True
Else
    CadastroProdutos.ddaoDinnamus.DefazerTransacao
End If

Exit Function
sdjskajdksa:
MsgBox Err.Description

End Function
Function Editar_Acao() As Boolean
On Error GoTo sdjskajdksa

If Not CadastroProdutos.ddaoDinnamus.ExecutaSQL("update cadproduto_UnidadesVenda set Quantidade=" & TirarVirgulaColocaPonto_Numero(txtQt) & ",codigobarra='" & txtCodigoBarraForn & "' where id=" & CodigoProdutoUnidadeID) Then Exit Function
       
Set rstTabela = dbgPrecos.DataSource

With rstTabela
    .MoveFirst
    While Not .EOF
            
           If rstTabela.Fields("valor").Value < 0 Then
              MsgBox "Preço informado na tabela : " & rstTabela.Fields("tabela").Value & " está inválido ", vbExclamation
              Exit Function
           End If
           If Not CadastroProdutos.ddaoDinnamus.ExecutaSQL("update itenstabelapreco set precovenda=" & TirarVirgulaColocaPonto_Numero(rstTabela.Fields("valor").Value) & " where chaveunica=" & rstTabela.Fields("itp_chaveunica").Value) Then Exit Function
          
          .MoveNext
    Wend
End With

Editar_Acao = True

Exit Function
sdjskajdksa:
MsgBox Err.Description
End Function


Function Incluir_Acao() As Boolean
On Error GoTo sdjskajdksa

If Not CadastroProdutos.ddaoDinnamus.ExecutaSQL("Insert into cadproduto_UnidadesVenda(CodigoProduto,Unidade,Quantidade,codigobarra) values (" & CadastroProdutos.tabeladegrades.Recordset!CHAVEUNICA & ",'" & dcUnidade.BoundText & "'," & TirarVirgulaColocaPonto_Numero(txtQt) & ",'" & txtCodigoBarraForn & "')") Then Exit Function
       
Dim rstTmpConsulta As New ADODB.Recordset

Set rstTmpConsulta = CadastroProdutos.ddaoDinnamus.GerarResultSet("select id from cadproduto_UnidadesVenda where codigoproduto=" & CadastroProdutos.tabeladegrades.Recordset!CHAVEUNICA & " and unidade=" & dcUnidade.BoundText)
       
If rstTmpConsulta.RecordCount > 0 Then

   CodigoProdutoUnidadeID = rstTmpConsulta.Fields("id").Value
End If
       
Set rstTabela = dbgPrecos.DataSource
With rstTabela
    .MoveFirst
    While Not .EOF
           If rstTabela.Fields("valor").Value < 0 Then
              MsgBox "Preço informado na tabela : " & rstTabela.Fields("tabela").Value & " está inválido ", vbExclamation
              Exit Function
           End If
            
           If Not CadastroProdutos.ddaoDinnamus.ExecutaSQL("insert into itenstabelapreco(codigoitem,codigo,precovenda) values (" & CodigoProdutoUnidadeID & "," & rstTabela.Fields("tp_chaveunica").Value & "," & TirarVirgulaColocaPonto_Numero(rstTabela.Fields("valor").Value) & ")") Then Exit Function
          
          .MoveNext
    Wend
End With

Incluir_Acao = True

Exit Function
sdjskajdksa:
MsgBox Err.Description
End Function

Private Sub cmdAddUnidade_Click()
On Error GoTo skjskdj
Dim cUnidade As String

cUnidade = InputBox("Digite o nome da unidade", "Inclusão de Unidade")
If Len(Trim(cUnidade)) > 0 Then
    If CadastroProdutos.ddaoDinnamus.GerarResultSet("select 1 from cadproduto_unidades where unidade ='" & cUnidade & "'").RecordCount = 0 Then
        If CadastroProdutos.ddaoDinnamus.ExecutaSQL("Insert into cadproduto_unidades(Unidade) values ('" & cUnidade & "')") Then
           MsgBox "Unidade incluida com sucesso", vbInformation
           UI_DataCombo_dcUnidades
        Else
           MsgBox "Não foi possível incluir a unidade", vbExclamation
        End If
    Else
           MsgBox "Não foi possível incluir a unidade. Essa unidade já existe", vbExclamation
    
    End If
    
End If


Exit Sub
skjskdj:
MsgBox Err.Description
End Sub

Private Sub dbgPrecos_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgPrecos_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub Form_Activate()
cmdIncluirOpcaoVEnda.Caption = "&" & modoTrabalho

UI_DataCombo_dcUnidades

MontarRstTabelas

Set dbgPrecos.DataSource = rstTabela

If modoTrabalho <> "Incluir" Then
    dcUnidade.Enabled = False
    
    cmdAddUnidade.Enabled = False

    Dim rstTmp As New ADODB.Recordset
   
    Set rstTabela = CadastroProdutos.ddaoDinnamus.GerarResultSet("select cu.codigo, cuv.id, cu.unidade,cuv.quantidade, cuv.codigobarra from cadproduto_UnidadesVenda cuv inner join cadproduto_unidades cu on cu.codigo=cuv.unidade  WHERE cuv.id=" & CodigoProdutoUnidadeID)
    
    With rstTabela
        dcUnidade.BoundText = .Fields("codigo").Value
        txtCodigoBarraForn = .Fields("codigobarra").Value
        txtQt = .Fields("quantidade").Value
    End With
End If

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"

End Sub
