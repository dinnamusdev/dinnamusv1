VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "c_Grid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private clColunas_c_Grid As New Collection
Private clBusca_c_Grid As New Collection

Public Function Add_CampoBusca(cCaption As String, cNomeCampo As String, Optional cMascara As String, Optional cOperadorBusca As String, Optional cTipoCampo As String) As Boolean
On Error GoTo sdjskj

Dim bBusca_Add As New c_Grid_Busca

With bBusca_Add
     .Caption = cCaption
     .Mascara = cMascara
     .NomeCampo = cNomeCampo
     .OperadorBusca = cOperadorBusca
     .TipoCampo = cTipoCampo
End With

clBusca_c_Grid.Add bBusca_Add


Add_CampoBusca = True

Exit Function
sdjskj:
MsgBox Err.Description
End Function
Public Function Add_Coluna(cNome As String, nTamanho As Long, Optional nAlinhamento As Integer, Optional cMascara As String) As Boolean
On Error GoTo sdjskj

Dim cColuna_Add As New c_Grid_Colunas

With cColuna_Add
    .Nome = cNome
    .Tamanho = nTamanho
    .Alinhamento = nAlinhamento
    .Mascara = cMascara
End With


clColunas_c_Grid.Add cColuna_Add


Add_Coluna = True

Exit Function
sdjskj:
MsgBox Err.Description
End Function


Private Function Query(cQuery As String) As Boolean
On Error GoTo skdjsk

If ParseQuery(cQuery) Then
   cQuery_Grid = cQuery
   Query = True
Else
    MsgBox "A Query informada não passou pelo parse sql", vbExclamation
End If


Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Function ParseQuery(ByVal cQuery As String) As Boolean
On Error GoTo skdjsk

cQuery = Replace(UCase(cQuery), "SELECT", "SELECT TOP 0")

Set rstTmp = dDaoDinnamus.GerarResultSet(cQuery)

If Not rstTmp Is Nothing Then
   ParseQuery = True
End If


Exit Function
skdjsk:
MsgBox Err.Description

End Function
Public Function Finaliza() As Boolean
On Error GoTo sjdksjk

rstTmp.Close

Set rstTmp = Nothing

Unload frm_c_Grid

Finaliza = True

Exit Function
sjdksjk:
MsgBox Err.Description
End Function
Public Function get_Colunas() As Collection
Set get_Colunas = clColuna_Grid
End Function

Public Function Inicializa(dDaoGrid As DAO_DinnamuS.Conexao, cQuery As String, Optional clColunas As Collection, Optional cCaption_Form As String, Optional nAltura_Form As Long, Optional nLargura_Form As Long, Optional bExibirFiltro_Grid As Boolean, Optional clBusca As Collection) As Boolean
On Error GoTo skdjsk

'Unload frm_c_Grid

If dDaoGrid.GetObjetoConexao.State <> adStateOpen Then
    MsgBox "A conexão enviada não esta aberta", vbExclamation
    Exit Function
End If

Set dDaoDinnamus = dDaoGrid

If Not Query(cQuery) Then Exit Function


'If rstTmp.Fields.Count <> clColunas.Count Then
'   MsgBox "O número de colunas retornada pela query é diferente das Lista de colunas informada", vbExclamation
'   Exit Function
'End If
nLargura_Form_Grid = nLargura_Form

nAltura_Form_Grid = nAltura_Form

bJaCarregouForm = False

bExibirFiltro = bExibirFiltro_Grid

If clColunas_c_Grid.Count > 0 Then
   Set clColuna_Grid = clColunas_c_Grid
Else
   Set clColuna_Grid = clColunas
End If


If clBusca_c_Grid.Count > 0 Then
   Set clBusca_Grid = clBusca_c_Grid
Else
   Set clBusca_Grid = clBusca
End If


With frm_c_Grid
    .lblCaption = cCaption_Form
    If .WindowState <> 1 Then
       .Width = nLargura_Form
       .Height = nAltura_Form
    End If
    
    Set .dbgResultado.DataSource = rstTmp

    If Not DefinirLayout_Grid() Then Exit Function
    
    Set .dbgResultado.DataSource = rstTmp
End With

If Not PreencherComboBusca() Then Exit Function

Inicializa = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
Public Function Exibir_Form(cStringBusca As String, n_IndiceBuscaPadrao As Integer, bForcaExibicaoTodosRegistros As Boolean, Optional bNaoExibirMSG_Inicial As Boolean) As Collection
On Error GoTo kfsdjkfsjd

Set clRegistroSelecionado = New Collection

If Not Preencher_Grid(bForcaExibicaoTodosRegistros) Then
   MsgBox "Não foi possível preencher o grid"
   Exit Function
End If
nIndiceBuscaPadrao = n_IndiceBuscaPadrao
cTextoBuscaPadrao = cStringBusca
'If Not bJaCarregouForm Then

'frm_c_Grid.PreparaUI
Debug.Print frm_c_Grid.WindowState
With frm_c_Grid
    .bJaPreparouUI = False
    .WindowState = 0
    '.Width = nLargura_Form_Grid
    '.Height = nAltura_Form_Grid
    .Show 1
End With
 '  bJaCarregouForm = True
'Else
   'Load frm_c_Grid
'sEnd If

Set Exibir_Form = clRegistroSelecionado

Exit Function
kfsdjkfsjd:
MsgBox Err.Description
Resume Next
End Function


Private Function Preencher_Grid(Optional bForcaAtualizacao As Boolean) As Boolean
On Error GoTo skdjsk

If bForcaAtualizacao Then
   Set rstTmp = dDaoDinnamus.GerarResultSet(cQuery_Grid)
End If

Set frm_c_Grid.dbgResultado.DataSource = rstTmp

If Not DefinirLayout_Grid() Then Exit Function

Preencher_Grid = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function



