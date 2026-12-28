VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form CadastroFilial 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Manutenção dos Locais de Estoque"
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   3075
      TabIndex        =   7
      Top             =   2475
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   495
      Left            =   555
      TabIndex        =   6
      Top             =   2475
      Width           =   1215
   End
   Begin MSDataListLib.DataCombo dcLojas 
      Height          =   315
      Left            =   165
      TabIndex        =   3
      Top             =   1035
      Width           =   4320
      _ExtentX        =   7620
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin VB.TextBox txtNome 
      Height          =   300
      Left            =   150
      TabIndex        =   1
      Top             =   285
      Width           =   4395
   End
   Begin MSDataListLib.DataCombo dcCaixa 
      Height          =   315
      Left            =   150
      TabIndex        =   5
      Top             =   1860
      Width           =   4320
      _ExtentX        =   7620
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin VB.Label Label3 
      Caption         =   "Caixa de Vinculação"
      Height          =   270
      Left            =   165
      TabIndex        =   4
      Top             =   1590
      Width           =   1830
   End
   Begin VB.Label Label2 
      Caption         =   "Loja de Vinculação"
      Height          =   270
      Left            =   180
      TabIndex        =   2
      Top             =   765
      Width           =   1830
   End
   Begin VB.Label Label1 
      Caption         =   "Nome"
      Height          =   270
      Left            =   195
      TabIndex        =   0
      Top             =   45
      Width           =   1215
   End
End
Attribute VB_Name = "CadastroFilial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
Unload Me
End Sub
Function Validar() As Boolean
On Error GoTo sdkjsk

If Not IsNumeric(dcCaixa.BoundText) Then
   MsgBox "Informe o <<caixa de Local>> para integração com a <<Loja Remota>>", vbInformation, "Campo Obrigatório"
   Exit Function
End If
   
If Not IsNumeric(dcLojas.BoundText) Then
   MsgBox "Informe a <<Loja Local>> para Integração com a <<Loja Remota>>", vbInformation, "Campo Obrigatório"
   Exit Function
End If

If Len(Trim(txtNome)) = 0 Then
   MsgBox "O nome da filial é obrigatório!!!", vbInformation, "Campo Obrigatório"
   Exit Function
End If
If Form1.lojaAtual.Recordset.AbsolutePosition <= 0 And Form1.lojaAtual.Recordset.RecordCount > 0 Then
  Form1.lojaAtual.Recordset.MoveFirst
End If

'If cnConexaoUniversal.Execute("select 1 from caixas where codigo=" & dcCaixa.BoundText & " and loja=" & Form1.lojaAtual.Recordset!codigo & " and not filial is null").RecordCount > 0 Then
'   MsgBox "O procedimento não pode ser realizado." & vbCrLf & vbCrLf & "O Caixa especificado já foi vinculado a uma filial !!!", vbExclamation
'   Exit Function
'End If

Validar = True

Exit Function
sdkjsk:
MsgBox Err.Description

End Function
Private Sub cmdOK_Click()
On Error GoTo sdkjskjd

If Not Validar() Then Exit Sub

Dim flFilial As New Filial
flFilial.CaixaIntegracao = dcCaixa.BoundText
flFilial.CODIGOLOJA = cadlojas.dtgrupo.Recordset!codigo
flFilial.LojaIntegracao = dcLojas.BoundText
flFilial.NomeFilial = txtNome

cnConexaoUniversal.BeginTrans

If CadastroFilial_IncluirFilial_Acao(flFilial) Then
   MsgBox "Filial " & txtNome & " Incluida com sucesso !!!!", vbInformation, "Inclusão de Filial"
   txtNome = ""
   dcCaixa = ""
   dcLojas = ""
   cnConexaoUniversal.CommitTrans
   cadlojas.AdoFiliais.Refresh
Else
   MsgBox "Não foi possivel incluir a Filial" & Repli(vbCrLf, 2) & cMensagemContateOSuporte, vbInformation
   cnConexaoUniversal.RollbackTrans
End If

 

Exit Sub
sdkjskjd:
MsgBox Err.Description

End Sub


Private Sub Form_Activate()
On Error GoTo skdjskj
    AbrirConexaoUniversal True
    
    Set dcLojas.RowSource = cnConexaoUniversal.Execute("select codigo,nome from lojas order by codigo")
    dcLojas.ListField = "Nome"
    dcLojas.BoundColumn = "Codigo"
    
    Set dcCaixa.RowSource = cnConexaoUniversal.Execute("select codigo,nome from caixas  union  select '0' CODIGO ,'<NÃO IDENTIFICADO>' NOME")
    dcCaixa.ListField = "Nome"
    dcCaixa.BoundColumn = "Codigo"
Exit Sub

skdjskj:
MsgBox Err.Description

End Sub

Private Sub Form_Unload(Cancel As Integer)
   FechaConexaoUniversal , True
End Sub

