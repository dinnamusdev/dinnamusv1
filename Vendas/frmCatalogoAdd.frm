VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmCatalogoAdd 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " "
   ClientHeight    =   5235
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   9255
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5235
   ScaleWidth      =   9255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1005
      Left            =   120
      TabIndex        =   12
      Top             =   4155
      Width           =   8955
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   2880
         Picture         =   "frmCatalogoAdd.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   135
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   5250
         Picture         =   "frmCatalogoAdd.frx":0A74
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   840
         Left            =   15
         TabIndex        =   13
         Top             =   120
         Width           =   8895
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados do catálogo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3930
      Left            =   165
      TabIndex        =   7
      Top             =   180
      Width           =   8925
      Begin VB.CheckBox chkExibirEstoque 
         Caption         =   "Exibir Estoque"
         DataField       =   "exibirestoque"
         Height          =   270
         Left            =   6255
         TabIndex        =   4
         Top             =   1965
         Width           =   1830
      End
      Begin VB.ListBox TabelasList 
         Height          =   1410
         ItemData        =   "frmCatalogoAdd.frx":1676
         Left            =   1845
         List            =   "frmCatalogoAdd.frx":1678
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   1980
         Width           =   3450
      End
      Begin VB.TextBox txtCatalogoNome 
         DataField       =   "descricao"
         Height          =   300
         Left            =   1845
         TabIndex        =   0
         Top             =   435
         Width           =   6585
      End
      Begin MSDataListLib.DataCombo dcCliente 
         DataField       =   "clientesidunico"
         Height          =   315
         Left            =   1845
         TabIndex        =   1
         Top             =   945
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "clientenome"
         BoundColumn     =   "clientecodigo"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcVendedor 
         DataField       =   "vendedorchaveunica"
         Height          =   315
         Left            =   1830
         TabIndex        =   2
         Top             =   1455
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "vendedorNome"
         BoundColumn     =   "vendedorCodigo"
         Text            =   ""
      End
      Begin VB.Label Label4 
         Caption         =   "Tabelas"
         Height          =   315
         Left            =   255
         TabIndex        =   11
         Top             =   1995
         Width           =   1245
      End
      Begin VB.Label Label3 
         Caption         =   "Vendedor"
         Height          =   315
         Left            =   270
         TabIndex        =   10
         Top             =   1470
         Width           =   1245
      End
      Begin VB.Label Label2 
         Caption         =   "Nome cátalogo"
         Height          =   315
         Left            =   285
         TabIndex        =   9
         Top             =   450
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Cliente"
         Height          =   315
         Left            =   285
         TabIndex        =   8
         Top             =   990
         Width           =   1245
      End
   End
End
Attribute VB_Name = "frmCatalogoAdd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public idCatalogo As Integer
Dim rstRegistro As New ADODB.Recordset

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo dfkjdkfj

If Not IsNumeric(dcVendedor.BoundText) Then
    MsgBox "Informe o vendedor", vbInformation
    Exit Sub
End If

If Not IsNumeric(dcCliente.BoundText) Then
    MsgBox "Informe o cliente", vbInformation
    Exit Sub
End If
Dim bSelecionouTab As Boolean
For i = 0 To TabelasList.ListCount - 1
    If TabelasList.Selected(i) Then
       bSelecionouTab = True
    End If
Next

If Not bSelecionouTab Then
   MsgBox "Nenhuma tabela foi selecionada", vbInformation
   Exit Sub
End If

If Len(Trim(txtCatalogoNome)) = 0 Then
    MsgBox "Informe o nome do catalogo", vbInformation
   Exit Sub
End If

If idCatalogo = 0 Then
    If frmCatalogo.dDAoCat.GerarResultSet("select 1 from catalogo where clientesidunico=" & dcCliente.BoundText & " and descricao='" & Trim(txtCatalogoNome) & "' and vendedorchaveunica=" & dcVendedor.BoundText).RecordCount <> 0 Then
       MsgBox "Não é possivel duplicatar catálogos. Esse catálogo já existe. ", vbInformation
       Exit Sub
    End If
Else
    Dim qt As Integer
    qt = frmCatalogo.dDAoCat.GerarResultSet("select 1 from catalogo where id <> " & idCatalogo & " and clientesidunico=" & dcCliente.BoundText & " and descricao='" & Trim(txtCatalogoNome) & "' and vendedorchaveunica=" & dcVendedor.BoundText).RecordCount
    If qt <> 0 Then
       MsgBox "Não é possivel duplicatar catálogos. Esse catálogo já existe. ", vbInformation
       Exit Sub
    End If

End If
If MsgBox("Confirma a criação do catalogo ?", vbQuestion + vbYesNo) = vbYes Then
  
    
    If Gravar() Then
       MsgBox "Catálogo incluido com sucesso", vbInformation
       frmCatalogo.iniciarUI_dbg
       Unload Me
    Else
      MsgBox "Não foi possível incluir o catálogo", vbInformation
  
    End If
    
    
End If



Exit Sub
dfkjdkfj:
MsgBox Err.Description
End Sub
Private Function Gravar() As Boolean
On Error GoTo sdksjdkjs


frmCatalogo.dDAoCat.IniciarTransaction

If Gravar_Acao() Then
   frmCatalogo.dDAoCat.GravarTransacao
Else
    frmCatalogo.dDAoCat.DefazerTransacao
End If



Gravar = True
Exit Function
sdksjdkjs:
MsgBox Err.Description
End Function

Private Function Gravar_Acao() As Boolean
On Error GoTo sdksjdkjs

Dim bREgistroNovo As Boolean
Set rstRegistro = frmCatalogo.dDAoCat.Gerar_ResultSet_Editaval("select * from catalogo where id=" & idCatalogo, adOpenStatic, adLockOptimistic)

If rstRegistro.RecordCount = 0 Then
   rstRegistro.AddNew
   bREgistroNovo = True
   rstRegistro.Fields("ID").Value = frmCatalogo.dDAoCat.GerarNovoCodigoTabela(frmCatalogo.dDAoCat.GetObjetoConexao.ConnectionString, "catalogo")
End If
rstRegistro.Fields("descricao").Value = txtCatalogoNome
rstRegistro.Fields("datacad").Value = date
rstRegistro.Fields("clientesidunico").Value = dcCliente.BoundText
rstRegistro.Fields("vendedorchaveunica").Value = dcVendedor.BoundText
rstRegistro.Fields("exibirestoque").Value = chkExibirEstoque.Value
rstRegistro.UpdateBatch adAffectAll


frmCatalogo.dDAoCat.ExecutaSQL ("delete from catalogotabelas where idcatalogo=" & idCatalogo)
Dim cNomeTabela As String
Dim cChaveUnicaTabela As String
Dim idcatalogotabelas As Integer
For i = 0 To TabelasList.ListCount - 1
    If TabelasList.Selected(i) Then
       bSelecionouTab = True
       
       cNomeTabela = TabelasList.List(i)
       
       cChaveUnicaTabela = Replace(Mid(cNomeTabela, InStr(cNomeTabela, "(") + 1), ")", "")
       
       idcatalogotabelas = frmCatalogo.dDAoCat.GerarNovoCodigoTabela(frmCatalogo.dDAoCat.GetObjetoConexao.ConnectionString, "catalogotabelas")
       
       frmCatalogo.dDAoCat.ExecutaSQL ("insert into catalogotabelas(id,idcatalogo,tabeladeprecochaveunica) values (" & idcatalogotabelas & "," & rstRegistro.Fields("ID").Value & "," & cChaveUnicaTabela & ")")
       
       
    End If
Next



Gravar_Acao = True
Exit Function
sdksjdkjs:
MsgBox Err.Description
End Function
Private Sub Form_Activate()
On Error GoTo djkjjk

Set rstRegistro = frmCatalogo.dDAoCat.GerarResultSet("select * from catalogo where id=" & idCatalogo)


dcCliente.BoundColumn = "idunico"
dcCliente.ListField = "nome"
Dim rstcliente As New ADODB.Recordset
Set rstcliente = frmCatalogo.dDAoCat.GerarResultSet("select idunico,codigo,nome +  '( ' + cast(codigo as varchar) +' )'   as nome  from clientes where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by nome")
Set dcCliente.RowSource = rstcliente  'frmCatalogo.dDAoCat.GerarResultSet("select codigo,nome from clientes where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by nome")

'Set dcVendedor.DataSource = rstRegistro
dcVendedor.BoundColumn = "chaveunica"
dcVendedor.ListField = "nome"
Set dcVendedor.RowSource = frmCatalogo.dDAoCat.GerarResultSet("select chaveunica,nome from vendedor where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by nome")
    

Dim rstTabelas As New ADODB.Recordset


Set rstTabelas = frmCatalogo.dDAoCat.GerarResultSet("select chaveunica,codigo,descricao from tabeladepreco where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value)
If rstTabelas.RecordCount > 0 Then

    rstTabelas.MoveFirst
    
    While Not rstTabelas.EOF
    
            TabelasList.AddItem rstTabelas.Fields("descricao").Value & " (" & rstTabelas.Fields("chaveunica").Value & ")"
            If idCatalogo > 0 Then
                If frmCatalogo.dDAoCat.GerarResultSet("select 1 from catalogotabelas where idcatalogo=" & idCatalogo & " and tabeladeprecochaveunica=" & rstTabelas.Fields("chaveunica").Value).RecordCount > 0 Then
                    TabelasList.Selected(TabelasList.ListCount - 1) = True
                    
                End If
            End If
            rstTabelas.MoveNext
    Wend

End If

If rstRegistro.RecordCount > 0 Then
   dcCliente.BoundText = rstRegistro.Fields("clientesidunico").Value
   dcVendedor.BoundText = rstRegistro.Fields("vendedorchaveunica").Value
   txtCatalogoNome = rstRegistro.Fields("descricao").Value
   chkExibirEstoque.Value = IIf(rstRegistro.Fields("exibirestoque").Value, 1, 0)
End If
    
    
Exit Sub
djkjjk:
    MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub
