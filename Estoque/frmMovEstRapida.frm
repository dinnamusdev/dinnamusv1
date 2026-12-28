VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmMovEstRapida 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Movimentação de Estoque"
   ClientHeight    =   3750
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5250
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3750
   ScaleWidth      =   5250
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1035
      Left            =   105
      TabIndex        =   11
      Top             =   -45
      Width           =   5055
      Begin VB.TextBox txtNomeProduto 
         Appearance      =   0  'Flat
         Height          =   825
         Left            =   75
         MultiLine       =   -1  'True
         TabIndex        =   12
         Top             =   150
         Width           =   4920
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados da Movimentação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2505
      Left            =   105
      TabIndex        =   6
      Top             =   1095
      Width           =   5040
      Begin MSMask.MaskEdBox mskDataMov 
         Height          =   300
         Left            =   1650
         TabIndex        =   0
         Top             =   390
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3915
         TabIndex        =   5
         Top             =   1815
         Width           =   1005
      End
      Begin VB.CommandButton cmdGravarMovimentacao 
         Caption         =   "&Ok"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2865
         TabIndex        =   4
         Top             =   1815
         Width           =   1005
      End
      Begin VB.TextBox txtQtd 
         Height          =   315
         Left            =   1650
         TabIndex        =   3
         Top             =   1830
         Width           =   1140
      End
      Begin MSDataListLib.DataCombo dcTipoMov 
         Height          =   315
         Left            =   1650
         TabIndex        =   2
         Top             =   1290
         Width           =   3330
         _ExtentX        =   5874
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcFilial 
         Height          =   315
         Left            =   1650
         TabIndex        =   1
         Top             =   810
         Width           =   3330
         _ExtentX        =   5874
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.Label Label4 
         Caption         =   "Data"
         Height          =   255
         Left            =   135
         TabIndex        =   10
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Filial"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   855
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Quantidade"
         Height          =   255
         Left            =   135
         TabIndex        =   8
         Top             =   1875
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Movimentação"
         Height          =   255
         Left            =   105
         TabIndex        =   7
         Top             =   1335
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmMovEstRapida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nIGChaveUnicaMov As Double
Private bExecFormActive As Boolean
Public dDaoCnx As New DAO_DinnamuS.conexao

Private Sub Command1_Click()

End Sub

Private Sub Command2_Click()
Me.Hide
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravarMovimentacao_Click()
On Error GoTo skdjskajk

If Not ValidarDados() Then Exit Sub

If MsgBox("Confirma a movimentação de estoque?", vbQuestion + vbYesNo) = vbYes Then
    Dim cCodMov As String
    Dim cTipoMov As String
    Dim vrCodTipoMov As Variant
    
    vrCodTipoMov = Split(dcTipoMov.BoundText, "|")
    
    If vrCodTipoMov(1) = "E" Then
        If VerificaAcesso("LiberarEntEstoqueMovimentacao", , , "Autorizar movimentação de Entrada") <> 1 Then
            Exit Sub
        End If
    ElseIf vrCodTipoMov(1) = "S" Then
        If VerificaAcesso("LiberarSaiEstoqueMovimentacao", , , "Autorizar movimentação de Saída") <> 1 Then
            Exit Sub
        End If
    End If

    If ProcessarEstoqueProduto(CStr(vrCodTipoMov(0)), dcTipoMov, CStr(vrCodTipoMov(1)), Form1.lojaAtual.Recordset!codigo, dcFilial.BoundText, nIGChaveUnicaMov, txtQtd, 0) Then
       MsgBox "Estoque Atualizado com sucesso", vbInformation
       
       Sincronismo_AtualizarUltimaModificacao_Produto CadastroProdutos.dtprod1.Recordset.Fields("chaveunica").Value, Form1.lojaAtual.Recordset!codigo, dDaoCnx
       
       bExecFormActive = False
       Me.Hide
    Else
       MsgBox "Não foi possivel atualizar o Estoque", vbInformation
    End If
End If

Exit Sub
skdjskajk:
MsgBox Err.Description
End Sub
Function ValidarDados() As Boolean
On Error GoTo skjdskjk

If Not IsDate(mskDataMov) Then
    MsgBox "Data inválida!!", vbExclamation
    Exit Function
End If

If Not IsNumeric(dcFilial.BoundText) Then
    MsgBox "Informe uma filial", vbExclamation
    Exit Function
End If


If InStr(dcTipoMov.BoundText, "|") <= 0 Then
    MsgBox "Informe uma movimentação", vbExclamation
    Exit Function
End If

If Not IsNumeric(txtQtd) Then
    MsgBox "Informe uma valor válido", vbExclamation
    Exit Function
End If

If CCur(txtQtd) <= 0 Then
   MsgBox "Informe um valor acima de 0 (zero)", vbExclamation
   Exit Function
End If

ValidarDados = True

Exit Function
skjdskjk:
MsgBox Err.Description
End Function
Private Sub Form_Activate()
On Error GoTo dkjskj

    If Not bExecFormActive Then
       If Not InicializarUI Then
          MsgBox "Não foi possível carregar a UI", vbExclamation
          Unload Me
        End If
        bExecFormActive = True
    End If
    
Exit Sub
dkjskj:
MsgBox Err.Description
End Sub

Function InicializarUI() As Boolean
On Error GoTo SDJSKJK

If Not InicializarUI_DCTipoMov() Then Exit Function

If Not InicializarUI_DCFilial() Then Exit Function

mskDataMov = Date

txtQtd = "0"

txtQtd.SetFocus

InicializarUI = True

Exit Function
SDJSKJK:
MsgBox Err.Description
End Function
Function InicializarUI_DCFilial() As Boolean
On Error GoTo SDJSKJK
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoCnx.GerarResultSet("select f.codigofilial, l.nome + '<' + f.nomefilial + '>' nomefilial from filial f inner join lojas l on l.codigo=f.codigoloja where l.codigo=" & Form1.lojaAtual.Recordset!codigo)

Set dcFilial.RowSource = rstTmp

dcFilial.BoundColumn = "Codigofilial"

dcFilial.ListField = "nomefilial"

dcFilial.BoundText = rstTmp.Fields("CodigoFilial").Value

InicializarUI_DCFilial = True

Exit Function
SDJSKJK:
MsgBox Err.Description
End Function

Function InicializarUI_DCTipoMov() As Boolean
On Error GoTo SDJSKJK

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoCnx.GerarResultSet("select cast(codigo as varchar) + '|' + Tipo CodigoTipo, descricao from tipomovestoque")

Set dcTipoMov.RowSource = rstTmp
dcTipoMov.BoundColumn = "CodigoTipo"
dcTipoMov.ListField = "descricao"
dcTipoMov.BoundText = rstTmp.Fields("CodigoTipo").Value

InicializarUI_DCTipoMov = True

Exit Function
SDJSKJK:
MsgBox Err.Description
End Function


Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    bExecFormActive = False
    Me.Hide
End If
End Sub

Private Sub Form_Load()
bExecFormActive = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
bExecFormActive = False
End Sub

Private Sub mskDataMov_GotFocus()
mskDataMov.Mask = "99/99/99"
End Sub

Private Sub mskDataMov_LostFocus()
mskDataMov.Mask = ""
End Sub

Function ProcessarEstoqueProduto(cCodMov As String, cNomeMov As String, cTipoMovEstoque As String, nCodigoLoja As Integer, nFilial As Integer, nIG_Chaveunica As Double, nQt As Currency, nCodigoMovTmp As Double) As Boolean
On Error GoTo skjdskjk


Set cnConexaoUniversal = dDaoCnx.GetObjetoConexao

cnConexaoUniversal.BeginTrans

If ProcessarEstoqueProduto_Acao(cCodMov, cNomeMov, cTipoMovEstoque, nCodigoLoja, nFilial, nIG_Chaveunica, nQt, 0) Then
   cnConexaoUniversal.CommitTrans
   ProcessarEstoqueProduto = True
Else
   cnConexaoUniversal.RollbackTrans
End If


Exit Function
skjdskjk:
MsgBox Err.Description
End Function
Function ProcessarEstoqueProduto_Acao(cCodMov As String, cNomeMov As String, cTipoMovEstoque As String, nCodigoLoja As Integer, nFilial As Integer, nIG_Chaveunica As Double, nQt As Currency, nCodigoMovTmp As Double) As Boolean
On Error GoTo skjdskjk

Dim nCodigoMovEstoque As Double

nCodigoMovEstoque = IncluirDadosMoviEstoque(cCodMov, cNomeMov, cTipoMovEstoque, nCodigoLoja, nFilial)

If Not Atendimento_RegistraItensMovEstoque(CDbl(nCodigoMovEstoque), CDbl(nIG_Chaveunica), CInt(cCodMov), cNomeMov, cTipoMovEstoque, Date, nQt, nCodigoLoja, , , , , nFilial) Then Exit Function

If Not Atendimento_BaixaEstoque(CDbl(nIG_Chaveunica), nQt, cTipoMovEstoque) Then Exit Function

If Not Atendimento_BaixaEstoque_Filial(CDbl(nIG_Chaveunica), nQt, cTipoMovEstoque, nFilial, nCodigoLoja) Then Exit Function

ProcessarEstoqueProduto_Acao = True
Exit Function
skjdskjk:
MsgBox Err.Description
End Function
Function IncluirDadosMoviEstoque(cCodMov As String, cNomeMov As String, cTipoMovEstoque As String, nCodigoLoja As Integer, nFilial As Integer) As Double
On Error GoTo kfjdkfjdk
Dim rstTmp As New ADODB.Recordset

Dim nCodigoMoviEstoque As Double

rstTmp.Open "select top 0 * from dadosmoviestoque", cnConexaoUniversal, adOpenStatic, adLockOptimistic

With rstTmp
     .AddNew
     !codigo = GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "dadosmoviestoque")
     !codmov = cCodMov
     !nomemov = cNomeMov
     !tipomov = cTipoMovEstoque
     !Data = Date
     !Feito = "S"
     !loja = nCodigoLoja
     !CodigoFilial = nFilial
     .Update
End With

IncluirDadosMoviEstoque = rstTmp!codigo

Exit Function
kfjdkfjdk:
MsgBox Err.Description
Resume Next

End Function


Private Sub txtQtd_GotFocus()

txtQtd.SelStart = 0
txtQtd.SelLength = Len(txtQtd)

End Sub


