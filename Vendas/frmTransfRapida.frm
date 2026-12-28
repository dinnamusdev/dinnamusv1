VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmTransfRapida 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Transferencia Rápida entre Filiais(Local)"
   ClientHeight    =   5295
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8610
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5295
   ScaleWidth      =   8610
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdLimpar 
      Caption         =   "&Limpar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   3600
      TabIndex        =   8
      Top             =   4470
      Width           =   1635
   End
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "&Confirmar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   1110
      TabIndex        =   7
      Top             =   4485
      Width           =   1635
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   6105
      TabIndex        =   9
      Top             =   4485
      Width           =   1635
   End
   Begin VB.Frame Frame1 
      Caption         =   "Transferência"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4350
      Left            =   45
      TabIndex        =   10
      Top             =   -30
      Width           =   8580
      Begin VB.Frame Frame6 
         Height          =   930
         Left            =   135
         TabIndex        =   17
         Top             =   3225
         Width           =   8175
         Begin VB.TextBox txtQTD 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   525
            Left            =   6960
            Locked          =   -1  'True
            TabIndex        =   6
            Top             =   195
            Width           =   1050
         End
         Begin VB.CommandButton cmdPesquisar 
            Caption         =   "&Pesquisar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   4620
            TabIndex        =   5
            Top             =   195
            Width           =   1125
         End
         Begin VB.TextBox txtProduto 
            Height          =   525
            Left            =   75
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            TabIndex        =   4
            Top             =   195
            Width           =   4500
         End
         Begin VB.Label Label4 
            Caption         =   "QUANT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Left            =   5865
            TabIndex        =   19
            Top             =   315
            Width           =   1065
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Local Estoque Destino"
         Height          =   930
         Left            =   4305
         TabIndex        =   15
         Top             =   1815
         Width           =   4065
         Begin MSDataListLib.DataCombo dcLocalDestino 
            Height          =   315
            Left            =   135
            TabIndex        =   3
            Top             =   330
            Width           =   3765
            _ExtentX        =   6641
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Loja Destino"
         Height          =   930
         Left            =   165
         TabIndex        =   14
         Top             =   1815
         Width           =   4065
         Begin MSDataListLib.DataCombo dcLojaDestino 
            Height          =   315
            Left            =   105
            TabIndex        =   2
            Top             =   315
            Width           =   3750
            _ExtentX        =   6615
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Local Estoque Origem"
         Height          =   930
         Left            =   4305
         TabIndex        =   12
         Top             =   540
         Width           =   4065
         Begin MSDataListLib.DataCombo dcLocalOrigem 
            Height          =   315
            Left            =   135
            TabIndex        =   1
            Top             =   330
            Width           =   3750
            _ExtentX        =   6615
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Loja Atual"
         Height          =   930
         Left            =   165
         TabIndex        =   11
         Top             =   540
         Width           =   4065
         Begin MSDataListLib.DataCombo dcLojaAtual 
            Height          =   315
            Left            =   75
            TabIndex        =   0
            Top             =   330
            Width           =   3765
            _ExtentX        =   6641
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Locked          =   -1  'True
            Text            =   ""
         End
      End
      Begin VB.Label Label3 
         BackColor       =   &H00808080&
         Caption         =   " PRODUTO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   15
         TabIndex        =   18
         Top             =   2895
         Width           =   8520
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         Caption         =   " DESTINO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   30
         TabIndex        =   16
         Top             =   1545
         Width           =   8520
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Caption         =   " ORIGEM"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   45
         TabIndex        =   13
         Top             =   270
         Width           =   8490
      End
   End
End
Attribute VB_Name = "frmTransfRapida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private pLocalizaProduto As New FUNCOES_EXTRAS.MetodosDeNegocio
Private pProdutoMov As New FUNCOES_EXTRAS.Produto
Private bActiveForm As Boolean
Private dDaoTrans As New DAO_DinnamuS.conexao

Private Sub cmdConfirmar_Click()
On Error GoTo dkjsdjks




If Not IsNumeric(txtQTD) Then
    MsgBox "Informe um Quantidade valida", vbExclamation
    Exit Sub
End If


If CInt(txtQTD) < 0 Or CInt(txtQTD) > 99999 Then
    MsgBox "Informe um Quantidade valida (1-99999)", vbExclamation
    Exit Sub
End If



If MsgBox("Confirma a transferência entre as filial?", vbQuestion + vbYesNo) = vbYes Then

   If VerificaAcesso("MovProdEst", , , "LIBERAÇÃO DE TRANF ENTRE LOJAS") = 0 Then
      MsgBox "FUNÇÃO DE TRANSF. NAO AUTORIZADO PARA O OPERADOR", vbExclamation
      Exit Sub
   End If
 

   If ProcessarTransfRapida(dcLojaAtual.BoundText, dcLocalDestino.BoundText, dcLocalOrigem.BoundText, dcLocalDestino.BoundText, pProdutoMov, Date, CInt(txtQTD)) Then
      MsgBox "Transferencia realizada com sucesso", vbInformation
      cmdLimpar_Click
   Else
      MsgBox "Não foi possível realizar a Transferencia ", vbExclamation
   End If
End If


Exit Sub
dkjsdjks:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdLimpar_Click()
txtProduto = ""
Set pProdutoMov = New FUNCOES_EXTRAS.Produto
txtQTD.Locked = True
txtQTD.BackColor = &H8000000F
txtQTD = ""
cmdPesquisar.SetFocus

End Sub

Private Sub cmdPesquisar_Click()
On Error GoTo skdjsk

SendKeys "{backspace}"
Dim pProduto As New FUNCOES_EXTRAS.Produto
Set pProduto = pLocalizaProduto.ConsultarProdutos(RetornaCodigoLojaMatriz, ".", True, RetornaCodigoTabelaDePreco(dDaoTrans.GetObjetoConexao))

If pProduto.CP_Codigo > 0 Then
   txtProduto = pProduto.CP_Codigo & " - " & pProduto.CP_Nome & vbCrLf & pProduto.IG_NomeCor & " " & pProduto.IG_CodTam
   Set pProdutoMov = pProduto
   
   txtQTD.Locked = False
   txtQTD.BackColor = &H80000005
   txtQTD.SetFocus

End If



Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

Private Sub dcLojaDestino_Change()
InicializaUI_FilialDestino dcLojaDestino.BoundText
End Sub

Private Sub Form_Activate()
If Not bActiveForm Then
   If Not InicializaUI Then
      MsgBox "Não foi possível carregar a UI", vbExclamation
      Unload Me
   End If
   bActiveForm = True
End If
End Sub

Private Sub Form_Load()
dDaoTrans.AbrirConexaoUniversal True
End Sub



Function InicializaUI() As Boolean
On Error GoTo sdkjskj

If Not IIf(IsNull(Form1.lojaAtual.Recordset.Fields("multifilial_local").Value), False, Form1.lojaAtual.Recordset.Fields("multifilial_local").Value) Then
    MsgBox "A  função de transferência rápida está disponível apenas para multi-filial LOCAL", vbExclamation
    Exit Function
End If

Dim nLojaOrigem As Integer
Dim nLojaDestino As Integer
Dim rstTMp As New ADODB.Recordset
Set rstTMp = dDaoTrans.GerarResultSet("select codigo,nome from lojas where codigo=" & Form1.lojaAtual.Recordset!Codigo)
Set dcLojaAtual.RowSource = rstTMp
dcLojaAtual.ListField = "nome"
dcLojaAtual.BoundColumn = "codigo"

If rstTMp.RecordCount > 0 Then
   nLojaOrigem = rstTMp("codigo").Value
   dcLojaAtual.BoundText = nLojaOrigem
   Set rstTMp = dDaoTrans.GerarResultSet("select codigofilial,nomefilial from filial where codigoloja=" & nLojaOrigem)
   Set dcLocalOrigem.RowSource = rstTMp
   dcLocalOrigem.BoundColumn = "codigofilial"
   dcLocalOrigem.ListField = "nomefilial"
   dcLocalOrigem.BoundText = rstTMp.Fields("codigofilial").Value
End If

Set rstTMp = dDaoTrans.GerarResultSet("select codigo,nome from lojas where codigo<>" & Form1.lojaAtual.Recordset!Codigo)
Set dcLojaDestino.RowSource = rstTMp
dcLojaDestino.ListField = "nome"
dcLojaDestino.BoundColumn = "codigo"
If rstTMp.RecordCount > 0 Then
   nLojaDestino = rstTMp.Fields("codigo").Value
   dcLojaDestino.BoundText = nLojaDestino
   
   Set rstTMp = dDaoTrans.GerarResultSet("select codigofilial,nomefilial from filial where codigoloja=" & nLojaDestino)
   Set dcLocalDestino.RowSource = rstTMp
   dcLocalDestino.BoundColumn = "codigofilial"
   dcLocalDestino.ListField = "nomefilial"
   dcLocalDestino.BoundText = rstTMp.Fields("codigofilial").Value
   
End If


InicializaUI = True
Exit Function
sdkjskj:
MsgBox Err.Description
End Function
Function InicializaUI_FilialDestino(nLojaDestino As Integer) As Boolean
On Error GoTo sdkjskj

Dim rstTMp As New ADODB.Recordset
Set rstTMp = dDaoTrans.GerarResultSet("select codigofilial,nomefilial from filial where codigoloja=" & nLojaDestino)
Set dcLocalDestino.RowSource = rstTMp
dcLocalDestino.BoundColumn = "codigofilial"
dcLocalDestino.ListField = "nomefilial"
dcLocalDestino.BoundText = rstTMp.Fields("codigofilial").Value
  



InicializaUI_FilialDestino = True
Exit Function
sdkjskj:
MsgBox Err.Description

End Function
Private Sub Form_Unload(Cancel As Integer)
dDaoTrans.FechaConexaoUniversal , True
End Sub
Function ProcessarTransfRapida(nCodigoLojaOrigem As Integer, nCodigoLojaDestino As Integer, nCodigoFilialOrigem As Integer, nCodigoFilialDestino As Integer, nProduto As FUNCOES_EXTRAS.Produto, dData As Date, nQTD As Integer) As Boolean
On Error GoTo sdkjskj


If dDaoTrans.IniciarTransaction Then
    If ProcessarTransfRapida_Acao(nCodigoLojaOrigem, nCodigoLojaDestino, nCodigoFilialOrigem, nCodigoFilialDestino, nProduto, dData, nQTD) Then
        dDaoTrans.GravarTransacao
        ProcessarTransfRapida = True
    Else
        dDaoTrans.DefazerTransacao
    End If
End If

ProcessarTransfRapida = True

Exit Function
sdkjskj:
MsgBox Err.Description

End Function


Function ProcessarTransfRapida_Acao(nCodigoLojaOrigem As Integer, nCodigoLojaDestino As Integer, nCodigoFilialOrigem As Integer, nCodigoFilialDestino As Integer, nProduto As FUNCOES_EXTRAS.Produto, dData As Date, nQTD As Integer) As Boolean
On Error GoTo sdkjskj

Set cnConexaoUniversal = dDaoTrans.GetObjetoConexao

If Not VerificaMovimentacaoDeEstoqueParaTransferencia() Then
   MsgBox "A Movimentação destinada para a transferência de mercadoria" & vbCrLf & _
   " < < NÃO ESTÁ CORRETAMENTE CONFIGURADA > >" & vbCrLf & vbCrLf & _
   "O Correto é:  Código [15] - Descrição [Saida por Transferencia] - Tipo [S]" & vbCrLf & vbCrLf & _
   "O Correto é:  Código [16] - Descrição [Entrada por Transferencia] - Tipo [E]" & vbCrLf & vbCrLf & _
   cMensagemProcedimentoNaoConcluido, vbInformation, "Problemas com Transferência"
        
   Exit Function
End If


Dim tTransferenciaEstoque As New TransferenciaEstoque

Dim rstTmpDadosTrans As New ADODB.Recordset
Dim rstItemABaixa As New ADODB.Recordset
Set rstTmpDadosTrans = dDaoTrans.Gerar_ResultSet_Editaval("select * from dadostransf where codigo=0", adOpenStatic, adLockBatchOptimistic)
With rstTmpDadosTrans
    .AddNew
    .Fields("data").Value = dData
    .Fields("feito").Value = "S"
    .Fields("loja").Value = nCodigoLojaOrigem
    .Fields("LOJADESTINO").Value = nCodigoLojaDestino
    .Fields("LocalEstoqueDestino").Value = nCodigoFilialDestino
    .Fields("situacao").Value = 10 'transfrapida
    .Update
End With

rstTmpDadosTrans.UpdateBatch adAffectCurrent

If Not dDaoTrans.ExecutaSQL("insert into ItensMovTrans(codigo,codprod,codigopai,descricao,data,quantidade,loja) values" & _
"(" & rstTmpDadosTrans.Fields("codigo").Value & "," & pProdutoMov.IG_ChaveUnica & "," & pProdutoMov.CP_Codigo & ",'" & pProdutoMov.CP_Nome & "',getdate()," & nQTD & "," & nCodigoLojaOrigem & ")") Then Exit Function


Set rstItemABaixa = dDaoTrans.GerarResultSet("select * from itensmovtrans where codigo=" & rstTmpDadosTrans.Fields("codigo").Value)

If Not BaixaEstoque("", rstItemABaixa, rstTmpDadosTrans.Fields("codigo").Value, 15, "Saida por Transferencia", "S", nCodigoLojaOrigem, True, , , nCodigoFilialOrigem, False, True) Then Exit Function

If Not BaixaEstoque("", rstItemABaixa, rstTmpDadosTrans.Fields("codigo").Value, 16, "Entrada por Transferencia", "E", nCodigoFilialOrigem, True, , , nCodigoFilialDestino) Then Exit Function

Auditar "TRANSFERENCIAS", "TRANF RAPIDA No." & rstTmpDadosTrans.Fields("codigo").Value & " - LJ.ORIGEM: " & nCodigoLojaOrigem & " - LJ.DESTINO: " & nCodigoLojaDestino


ProcessarTransfRapida_Acao = True

Exit Function
sdkjskj:
MsgBox Err.Description

End Function

Private Sub txtQTD_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdConfirmar.SetFocus
End If
End Sub
