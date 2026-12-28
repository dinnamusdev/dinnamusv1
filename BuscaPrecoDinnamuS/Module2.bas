Attribute VB_Name = "Module2"
Private pProduto As New FUNCOES_EXTRAS.Produto
Private feFuncoes As New FUNCOES_EXTRAS.MetodosDeNegocio
Private rstTMp As New ADODB.Recordset
Public dDao As New DAO_DinnamuS.Conexao
Public clListaCampos  As New Collection

Sub Main()
On Error GoTo aksjdkasjk

If Not BuscaPreco_InicializarConexao() Then
   MsgBox "Não foi possível iniciar a conexão com o banco. O terminal de consulta não inicializado", vbExclamation
   End
Else
    Form1.Show
End If

Exit Sub
aksjdkasjk:
MsgBox Err.Description

End Sub

Function BuscaPreco_InicializarStringConexao() As String
On Error GoTo aksjdkasjk
Dim vSource As String, vCatalog As String, vPassWord As String, vId As String
Dim vStringConect  As String
vSource = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo"))
vCatalog = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco"))
vId = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login"))

vPassWord = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha"))


vStringConect = "Provider=SQLOLEDB.1;Password=" & vPassWord & _
                    ";Persist Security Info=True;User ID=" & vId & _
                    ";Initial Catalog=" & vCatalog & _
                    ";Data Source=" & vSource


BuscaPreco_InicializarStringConexao = vStringConect

Exit Function
aksjdkasjk:
MsgBox Err.Description


End Function


Function BuscaPreco_InicializarConexao() As Boolean
On Error GoTo skjskjk

BuscaPreco_InicializarConexao = dDao.AbrirConexaoUniversal(True)

Exit Function
skjskjk:
MsgBox Err.Description
End Function

Function BuscaPreco_PesquisaProduto(cCodigoBarra As String) As Collection
On Error GoTo skjskjdk

Dim nLoja As Integer
Dim nTabPrecoPadrao As Integer
Dim clRetorno As New Collection

nLoja = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva"))

nTabPrecoPadrao = BuscaPreco_TabelaPadrao(nLoja)
If nTabPrecoPadrao > 0 Then


    Set pProdutoSelecionado = New Produto
    
    If Not LocalizacaoRapidaProduto(CStr(BuscaPreco_TratarString(cCodigoBarra)), CInt(nLoja), True, CInt(nTabPrecoPadrao), 0) Then Exit Function
    
    With clRetorno
            If pProdutoSelecionado.CP_Codigo > 0 Then
                .Add pProdutoSelecionado.CP_Codigo, "Codigo"
                .Add pProdutoSelecionado.CP_Nome, "Nome"
                .Add pProdutoSelecionado.ITP_PrecoVenda, "Preco"
            Else
                Set BuscaPreco_PesquisaProduto = clRetorno
            End If
    End With
    
    Set BuscaPreco_PesquisaProduto = clRetorno
    
Else
    Set BuscaPreco_PesquisaProduto = clRetorno
End If

Exit Function
skjskjdk:
MsgBox Err.Description
End Function

Function BuscaPreco_TabelaPadrao(nLoja As Integer) As Integer
On Error GoTo skjskjdk
Dim nTabPrecoPadrao As Integer
Dim cRetorno As String
cRetorno = CStr(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "BuscaPreco_TabelaPrecoPadrao"))
If Len(Trim(CStr(cRetorno))) > 0 And IsNumeric(cRetorno) Then
    BuscaPreco_TabelaPadrao = CInt(cRetorno)
Else
     
        Set rstTMp = dDao.GerarResultSet("select top 1 chaveunica  from tabeladepreco where loja=" & nLoja)
        With rstTMp
             If .RecordCount > 0 Then
                BuscaPreco_TabelaPadrao = .Fields("Chaveunica").Value
             End If
        End With
   
End If

Exit Function
skjskjdk:
MsgBox Err.Description
Resume Next
End Function

Function BuscaPreco_TratarString(cString) As String
On Error GoTo skjskjdk:
Dim cStringOk As String

For i = 1 To Len(cString)
    If UCase(Mid(cString, i, 1)) Like "[A-Z]" Or UCase(Mid(cString, i, 1)) Like "[0-9]" Then
       cStringOk = cStringOk & Mid(cString, i, 1)
    End If
Next

BuscaPreco_TratarString = cStringOk

Exit Function
skjskjdk:
MsgBox Err.Description
Resume Next

End Function
