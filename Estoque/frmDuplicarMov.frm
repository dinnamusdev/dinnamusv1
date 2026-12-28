VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmDuplicarMov 
   Caption         =   "Duplicar movimentação"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form2"
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "&Confirmar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1515
      TabIndex        =   3
      Top             =   2250
      Width           =   1515
   End
   Begin VB.CheckBox chkProcessarEstoque 
      Caption         =   "Processar estoque automaticamente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   105
      TabIndex        =   2
      Top             =   1620
      Value           =   1  'Checked
      Width           =   4230
   End
   Begin MSDataListLib.DataCombo dcLoja 
      Height          =   315
      Left            =   90
      TabIndex        =   0
      Top             =   405
      Width           =   4320
      _ExtentX        =   7620
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcFilial 
      Height          =   315
      Left            =   90
      TabIndex        =   1
      Top             =   1110
      Width           =   4275
      _ExtentX        =   7541
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin VB.Label Label7 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   945
      Left            =   75
      TabIndex        =   6
      Top             =   1980
      Width           =   4440
   End
   Begin VB.Label Label2 
      Caption         =   "Filial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   105
      TabIndex        =   5
      Top             =   855
      Width           =   900
   End
   Begin VB.Label Label1 
      Caption         =   "Loja"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   135
      TabIndex        =   4
      Top             =   135
      Width           =   900
   End
End
Attribute VB_Name = "frmDuplicarMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigomovorigem As Double
Public localestoquedestino As Double
Public novoCodigoDadosMovi As Double

Dim dDaoCnx As New DAO_DinnamuS.conexao


Private Sub cmdConfirmar_Click()


If IsNumeric(dcFilial.BoundText) And IsNumeric(dcLoja.BoundText) Then
    
    If MsgBox("Confirma a duplicação da movimentação " & codigomovorigem & " ?", vbQuestion + vbYesNo) = vbNo Then
        Exit Sub
    End If
    
    If dDaoCnx.GerarResultSet("select 1 from dadosmoviestoque where codigotmp=" & codigomovorigem).RecordCount > 0 Then
        MsgBox "A Movimentação já foi duplicada!!!!", vbExclamation
        Exit Sub
    End If
    
    novoCodigoDadosMovi = processarDuplicacao()
    If chkProcessarEstoque.Value = 1 Then
        If Not processaarEstoque(novoCodigoDadosMovi, dcLoja.BoundText, dcFilial.BoundText) Then
            MsgBox "Não foi possível processar a mov de estoque", vbExclamation
            Exit Sub
        End If
    End If
    
    If novoCodigoDadosMovi > 0 Then
        MsgBox "A movimentação : " & codigomovorigem & " foi duplicada com sucesso!!", vbInformation, "Procedimento OK"
    End If
    
    Unload Me
Else
    MsgBox "Campos obrigatórios não foram informados"
End If
End Sub

Private Sub dcLoja_Change()
If IsNumeric(dcLoja.BoundText) Then
   Dim rstFilial As ADODB.Recordset
   Set rstFilial = dDaoCnx.GerarResultSet("select codigofilial, nomefilial from filial where codigoloja=" & dcLoja.BoundText)
   
   Set dcFilial.RowSource = rstFilial
   dcFilial.BoundColumn = "codigofilial"
   dcFilial.ListField = "nomefilial"
   
   If rstFilial.RecordCount > 0 Then
      dcFilial.BoundText = rstFilial.Fields("codigofilial").Value
   End If
   
   
Else
   Set dcFilial.RowSource = Nothing
End If
End Sub

Private Sub Form_Activate()
IniciarUI
 
cmdConfirmar.SetFocus
End Sub

Private Sub Form_Load()
    dDaoCnx.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    dDaoCnx.FechaConexaoUniversal , True
End Sub

Function IniciarUI() As Boolean
On Error GoTo ksjdksj
Dim rstLoja As ADODB.Recordset

Set rstLoja = dDaoCnx.GerarResultSet("select codigo,nome from lojas where codigo<>" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by codigo")
novoCodigoDadosMovi = 0

Set dcLoja.RowSource = rstLoja
dcLoja.ListField = "nome"
dcLoja.BoundColumn = "codigo"

If rstLoja.RecordCount > 0 Then
   dcLoja.BoundText = rstLoja.Fields("codigo").Value
End If

IniciarUI = True




Exit Function
ksjdksj:
MsgBox Err.Description
End Function

Function processarDuplicacao() As Double

Dim ret As Double
dDaoCnx.IniciarTransaction

ret = processarDuplicacaoAction()

If ret > 0 Then
    dDaoCnx.GravarTransacao
Else
    dDaoCnx.DefazerTransacao
End If

processarDuplicacao = ret


End Function
Function processarDuplicacaoAction() As Double
On Error GoTo skjdksj

Dim cnCommand As New ADODB.Command
 

With cnCommand
    Set .ActiveConnection = dDaoCnx.GetObjetoConexao
    .Parameters.Append .CreateParameter("@codigomovorigem", adBigInt, adParamInput, 0, codigomovorigem)
    .Parameters.Append .CreateParameter("@localestoquedestino", adBigInt, adParamInput, 0, dcFilial.BoundText)
    .Parameters.Append .CreateParameter("@novoCodigoDadosMovi", adBigInt, adParamOutput, 0)
    .CommandText = "duplicar_movimentacao"
    .CommandType = adCmdStoredProc
    .Execute
End With

processarDuplicacaoAction = cnCommand.Parameters("@novoCodigoDadosMovi").Value


Exit Function
skjdksj:
MsgBox Err.Description
End Function


Function processaarEstoque(CodigoMov As Double, nLoja As Integer, nFilal As Integer) As Boolean
On Error GoTo skdjsjkdk

  

    Dim rstDadosmov As ADODB.Recordset
    Dim rstItensMov As ADODB.Recordset
    Set rstDadosmov = dDaoCnx.GerarResultSet("select * from dadosmoviestoque where codigo=" & CodigoMov)
    Set rstItensMov = dDaoCnx.GerarResultSet("select * from itensmovestoque where codigo=" & CodigoMov)
    

    Dim meMovEstoque As New MovimentacaoEstoque
    meMovEstoque.codigo = CodigoMov
    meMovEstoque.Data = Date
    meMovEstoque.CodigoTipoMovimentacao = rstDadosmov.Fields("codmov").Value
    meMovEstoque.NomeMovimentacao = rstDadosmov.Fields("nomemov").Value
    meMovEstoque.TipoMovimentacao = rstDadosmov.Fields("tipomov").Value
    meMovEstoque.loja = nLoja
    meMovEstoque.obs = CodigoMov
    
    meMovEstoque.Filial = nFilal
    
    processaarEstoque = Grava_Movimentacao(meMovEstoque, rstItensMov)
    

Exit Function
skdjsjkdk:
MsgBox Err.Description

End Function
