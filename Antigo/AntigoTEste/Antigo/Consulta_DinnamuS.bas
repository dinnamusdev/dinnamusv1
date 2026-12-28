Attribute VB_Name = "Consulta_DinnamuS"
Private String_Coneccao As String
Public rstSequenciaDeBusca As New ADODB.Recordset

Public Function Set_Coneccao(Str As String) As String
On Error GoTo FalhaStr
    
    If Len(Trim(Str)) > 0 Then
        String_Coneccao = Str
    End If

Exit Function
FalhaStr:
MsgBox Err.Description
Resume Next
End Function

Function ExecutaSQL(cStringSQL As String, cStringConnection As String, Optional bRetorno As Boolean) As ADODB.Recordset

On Error GoTo ksjdksjk

Dim connGenerica As New ADODB.Connection

connGenerica.Open cStringConnection

If bRetorno Then
   Set ExecutaSQL = connGenerica.Execute(cStringSQL)
Else
    connGenerica.Execute (cStringSQL)
End If

Exit Function
ksjdksjk:
MsgBox Err.Description
Resume Next

End Function

Public Function Consulta_Produto(Pesquisa As String, CodTabPreco As Integer, CodigoLoja As Integer) As Variant

'Retorno 1: É uma variante com produto e grade .
'Retorno 2: É apena uma variante com um produto.
'Retorno 3: É uma variante com um produto vindo de uma balança, sua grade e seu peso.
'Retorno 4: Não retorna nada
'Retorno 5: O Produto esta bloqueado

Dim Retorno As Variant

On Error GoTo FalhaConsulta

Dim cmd As New ADODB.Command
Dim tabeladegrades As New ADODB.Recordset
Dim CadProduto As New ADODB.Recordset
Dim cCodigoPLU, nQtPesoBalanca, codUnidadeVenda As Double
Dim StringPadrao As String

    ncodproduto = 0
    ncodgardeproduto = 0
    StringPadrao = "SELECT IDProduto AS CODIGO, CodProduto, IDGrade AS CHAVEUNICA, cor, tamanho, CODBARRAFORN, CODBARRAINT, REFERENCIA, Estoque, CodProdutoUnidade, Unidade," & _
    "codunidade, Qtd, IDPreco, CodTabelaPreco, NomeTabelaPreco, PRECOVENDA AS Venda, DestinoProduto, loja FROM PRECOS_DE_VENDA WHERE (loja = " & CodigoLoja & ") AND (CodTabelaPreco = " & CodTabPreco & ")"

    cmd.ActiveConnection = String_Coneccao
    If tabeladegrades.State = 1 Then
        tabeladegrades.Close
    End If
    If CadProduto.State = 1 Then
        CadProduto.Close
    End If
    tabeladegrades.CursorLocation = adUseClient
    CadProduto.CursorLocation = adUseClient
        
    If Trim(Pesquisa) Like "*#*" And InStr(1, Trim(Pesquisa), " ") = 0 Then
        ncodproduto = 0
        ncodgardeproduto = 0
        cmd.CommandText = StringPadrao & " AND (Controle='P') AND (REFERENCIA ='" & Pesquisa & "')"
        tabeladegrades.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If tabeladegrades.RecordCount > 0 Then
           Retorno = Array("1", tabeladegrades)
        Else
            tabeladegrades.Close
            cmd.CommandText = StringPadrao & " AND (Controle='P') AND (CODBARRAINT ='" & Val(Pesquisa) & "')"
            tabeladegrades.Open cmd, , adOpenDynamic, adLockBatchOptimistic
            If tabeladegrades.RecordCount > 0 Then
                Retorno = Array("1", tabeladegrades)
            Else
                tabeladegrades.Close
                cmd.CommandText = StringPadrao & " AND (Controle='P') AND (CODBARRAFORN ='" & Pesquisa & "')"
                tabeladegrades.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                If tabeladegrades.RecordCount > 0 Then
                    Retorno = Array("1", tabeladegrades)
                Else
                    tabeladegrades.Close
                    If Left(Pesquisa, 1) = "2" And Len(Pesquisa) > 10 Then
                        cCodigoPLU = Val(Mid(vCodProdBalnca, 2, 6))
                        cmd.CommandText = "select * from cadproduto where loja=" & CodigoLoja & " and cadproduto.ref=" & cCodigoPLU
                        CadProduto.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                        With CadProduto
                             If .RecordCount > 0 Then
                                cmd.CommandText = StringPadrao & " AND (Controle='P') AND (IDProduto=" & Pesquisa & "')"
                                tabeladegrades.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                                If tabeladegrades.RecordCount > 0 Then
                                    nQtPesoBalanca = Val(FormatStringEmPeso(Mid(vCodProdBalnca, 8, 5)))
                                    Retorno = Array("3", tabeladegrades, nQtPesoBalanca)
                                End If
                             Else
                                Retorno = Array("4")
                             End If
                        End With
                    Else
                        If CadProduto.State = 1 Then
                            tabeladegrades.Close
                        End If
                        If CadProduto.State = 1 Then
                            CadProduto.Close
                        End If
                        cmd.CommandText = "select * from cadproduto where loja=" & CodigoLoja & " and codigo=" & Val(Pesquisa)
                        CadProduto.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                        With CadProduto
                            If .RecordCount = 0 Then
                                Retorno = Array("4")
                            ElseIf !bloqueado = True Then
                                Retorno = Array("5")
                            Else
                                cmd.CommandText = StringPadrao & " AND (Controle='P') AND (IDProduto ='" & CadProduto!chaveunica & "') AND Controle='P'"
                                tabeladegrades.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                                Retorno = Array("2", tabeladegrades)
                            End If
                        End With
                    End If
                End If
            End If
        End If
    End If
    Consulta_Produto = Retorno

Exit Function
FalhaConsulta:
MsgBox Err.Description
Consulta_Produto = "4"
Resume Next
End Function

Public Function Consulta_Produto_IDGrade(IDGrade As String, CodTabPreco As Integer, CodigoLoja As Integer) As ADODB.Recordset
On Error GoTo Erro

Dim cmd As New ADODB.Command
Dim tabeladegrades As New ADODB.Recordset
Dim StringPadrao As String

    StringPadrao = "SELECT IDProduto AS CODIGO, CodProduto, IDGrade AS CHAVEUNICA, cor, tamanho, CODBARRAFORN, CODBARRAINT, REFERENCIA, Estoque, CodProdutoUnidade, Unidade," & _
    "codunidade, Qtd, IDPreco, CodTabelaPreco, NomeTabelaPreco, PRECOVENDA AS Venda, DestinoProduto, Controle, loja FROM PRECOS_DE_VENDA WHERE (loja = " & CodigoLoja & ") AND (CodTabelaPreco = " & CodTabPreco & ")"

    cmd.ActiveConnection = String_Coneccao
    
    cmd.CommandText = StringPadrao & " AND (IDgrade=" & IDGrade & ") AND (CodTabelaPreco=" & CodTabPreco & ") AND (Controle='P') AND Loja=" & CodigoLoja
    tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
    If tabeladegrades.RecordCount > 0 Then
        Set Consulta_Produto_IDGrade = tabeladegrades
    Else
        tabeladegrades.Close
        cmd.CommandText = "SELECT * FROM PRECOS_DE_VENDA WHERE IDProduto is null"
        tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
        Set Consulta_Produto_IDGrade = tabeladegrades
    End If

Exit Function
Erro:
MsgBox Err.Description
tabeladegrades.Close
End Function

Public Function Consulta_Produto_IDProduto(IDProduto As String, CodTabPreco As Integer, CodigoLoja As Integer) As ADODB.Recordset
On Error GoTo Erro

Dim cmd As New ADODB.Command
Dim tabeladegrades As New ADODB.Recordset
Dim StringPadrao As String

    StringPadrao = "SELECT IDProduto AS CODIGO, CodProduto, IDGrade AS CHAVEUNICA, cor, tamanho, CODBARRAFORN, CODBARRAINT, REFERENCIA, Estoque, CodProdutoUnidade, Unidade," & _
    "codunidade, Qtd, IDPreco, CodTabelaPreco, NomeTabelaPreco, PRECOVENDA AS Venda, DestinoProduto, Controle, loja FROM PRECOS_DE_VENDA WHERE (loja = " & CodigoLoja & ") AND (CodTabelaPreco = " & CodTabPreco & ")"

    cmd.ActiveConnection = String_Coneccao
    
    cmd.CommandText = StringPadrao & " AND (IDProduto=" & IDProduto & ") AND (CodTabelaPreco=" & CodTabPreco & ") AND (Controle='P') AND Loja=" & CodigoLoja
    tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
    If tabeladegrades.RecordCount > 0 Then
        Set Consulta_Produto_IDProduto = tabeladegrades
    Else
        tabeladegrades.Close
        cmd.CommandText = "SELECT * FROM PRECOS_DE_VENDA WHERE IDProduto is null"
        tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
        Set Consulta_Produto_IDProduto = tabeladegrades
    End If
    
Exit Function
Erro:
MsgBox Err.Description
tabeladegrades.Close
End Function

Public Function Consulta_Produto_NomeProduto(NomeProduto As String, CodTabPreco As Integer, CodigoLoja As Integer) As ADODB.Recordset
On Error GoTo Erro

Dim cmd As New ADODB.Command
Dim tabeladegrades As New ADODB.Recordset
Dim CadProduto As New ADODB.Recordset
Dim IDProduto As Double

    cmd.ActiveConnection = String_Coneccao
    cmd.CommandText = "SELECT cadproduto.chaveunica, cadproduto.loja, cadproduto.Codigo, cadproduto.nome, cadproduto.bloqueado, cadproduto.ICMS, cadproduto.Tributaçãoicms, cadproduto.Codaliquota, cadproduto.NOMEIMPRESSO, " & _
                "cadproduto.Percentualdeicms, cadproduto.Classificaçãofiscal, cadproduto.PermitirDesconto, ProdutoUnidade.qtd, ProdutoUnidade.DestinoProduto, TabUnidades.Simbolo AS unidade, cadproduto.ultimopreco " & _
                "FROM ProdutoUnidade INNER JOIN TabUnidades ON ProdutoUnidade.codunidade = TabUnidades.Codigo INNER JOIN cadproduto ON ProdutoUnidade.Codigo = cadproduto.unidade " & _
                "where cadproduto.nome LIKE '" & NomeProduto & "%' ORDER BY cadproduto.nome"
    CadProduto.Open cmd, , adOpenStatic, adLockReadOnly
    If CadProduto.RecordCount > 0 Then
        Set Consulta_Produto_NomeProduto = CadProduto
    Else
        CadProduto.Close
        cmd.CommandText = "SELECT * FROM cadproduto WHERE chaveunica is null"
        CadProduto.Open cmd, , adOpenStatic, adLockReadOnly
        Set Consulta_Produto_NomeProduto = CadProduto
    End If
    
Exit Function
Erro:
MsgBox Err.Description
CadProduto.Close
End Function

Public Function Consulta_Produto_Referencia(Referencia As String, CodTabPreco As Integer, CodigoLoja As Integer) As ADODB.Recordset
On Error GoTo Erro

Dim cmd As New ADODB.Command
Dim tabeladegrades As New ADODB.Recordset
Dim StringPadrao As String

    StringPadrao = "SELECT IDProduto AS CODIGO, CodProduto, IDGrade AS CHAVEUNICA, cor, tamanho, CODBARRAFORN, CODBARRAINT, REFERENCIA, Estoque, CodProdutoUnidade, Unidade," & _
    "codunidade, Qtd, IDPreco, CodTabelaPreco, NomeTabelaPreco, PRECOVENDA AS Venda, DestinoProduto, Controle, loja FROM PRECOS_DE_VENDA WHERE (loja = " & CodigoLoja & ") AND (CodTabelaPreco = " & CodTabPreco & ")"

    cmd.ActiveConnection = String_Coneccao
    
    cmd.CommandText = StringPadrao & " AND (REFERENCIA ='" & Referencia & "') AND (CodTabelaPreco=" & CodTabPreco & ") AND (Controle='P') AND Loja=" & CodigoLoja
    tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
    If tabeladegrades.RecordCount > 0 Then
        Set Consulta_Produto_Referencia = tabeladegrades
    Else
        tabeladegrades.Close
        cmd.CommandText = "SELECT * FROM PRECOS_DE_VENDA WHERE IDProduto is null"
        tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
        Set Consulta_Produto_Referencia = tabeladegrades
    End If
    
Exit Function
Erro:
MsgBox Err.Description
tabeladegrades.Close
End Function

Public Function Consulta_Produto_CodBarraInterno(CodBarraInterno As String, CodTabPreco As Integer, CodigoLoja As Integer) As ADODB.Recordset
On Error GoTo Erro

Dim cmd As New ADODB.Command
Dim tabeladegrades As New ADODB.Recordset
Dim StringPadrao As String

    StringPadrao = "SELECT IDProduto AS CODIGO, CodProduto, IDGrade AS CHAVEUNICA, cor, tamanho, CODBARRAFORN, CODBARRAINT, REFERENCIA, Estoque, CodProdutoUnidade, Unidade," & _
    "codunidade, Qtd, IDPreco, CodTabelaPreco, NomeTabelaPreco, PRECOVENDA AS Venda, DestinoProduto, Controle, loja FROM PRECOS_DE_VENDA WHERE (loja = " & CodigoLoja & ") AND (CodTabelaPreco = " & CodTabPreco & ")"

    cmd.ActiveConnection = String_Coneccao
    
    cmd.CommandText = StringPadrao & " AND (CODBARRAINT ='" & Val(CodBarraInterno) & "') AND (CodTabelaPreco=" & CodTabPreco & ") AND (Controle='P') AND Loja=" & CodigoLoja
    tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
    If tabeladegrades.RecordCount > 0 Then
        Set Consulta_Produto_CodBarraInterno = tabeladegrades
    Else
        tabeladegrades.Close
        cmd.CommandText = "SELECT * FROM PRECOS_DE_VENDA WHERE IDProduto is null"
        tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
        Set Consulta_Produto_CodBarraInterno = tabeladegrades
    End If
    
Exit Function
Erro:
MsgBox Err.Description
tabeladegrades.Close
End Function

Public Function Consulta_Produto_CodBarraFornecedor(CodBarraFornecedor As String, CodTabPreco As Integer, CodigoLoja As Integer) As ADODB.Recordset
On Error GoTo Erro

Dim cmd As New ADODB.Command
Dim tabeladegrades As New ADODB.Recordset
Dim StringPadrao As String

    StringPadrao = "SELECT IDProduto AS CODIGO, CodProduto, IDGrade AS CHAVEUNICA, cor, tamanho, CODBARRAFORN, CODBARRAINT, REFERENCIA, Estoque, CodProdutoUnidade, Unidade," & _
    "codunidade, Qtd, IDPreco, CodTabelaPreco, NomeTabelaPreco, PRECOVENDA AS Venda, DestinoProduto, Controle, loja FROM PRECOS_DE_VENDA WHERE (loja = " & CodigoLoja & ") AND (CodTabelaPreco = " & CodTabPreco & ")"

    cmd.ActiveConnection = String_Coneccao
    
    cmd.CommandText = StringPadrao & " AND (CODBARRAFORN ='" & CodBarraFornecedor & "') AND (CodTabelaPreco=" & CodTabPreco & ") AND (Controle='P') AND Loja=" & CodigoLoja
    tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
    If tabeladegrades.RecordCount > 0 Then
        Set Consulta_Produto_CodBarraFornecedor = tabeladegrades
    Else
        tabeladegrades.Close
        cmd.CommandText = "SELECT * FROM PRECOS_DE_VENDA WHERE IDProduto is null"
        tabeladegrades.Open cmd, , adOpenStatic, adLockReadOnly
        Set Consulta_Produto_CodBarraFornecedor = tabeladegrades
    End If
    
Exit Function
Erro:
MsgBox Err.Description
tabeladegrades.Close
End Function

Public Function Consulta_Unidades_Produto(IDGradeProduto As String, CodTabPreco As Integer, CodigoLoja As Integer) As ADODB.Recordset
On Error GoTo Erro

Dim cmd As New ADODB.Command
Dim rs As New ADODB.Recordset
Dim StringPadrao As String

    StringPadrao = "SELECT NomeUnidade + ' com ' + CONVERT(varchar, Qtd) AS Lista, IDProduto AS CODIGO, CodProduto, IDGrade AS CHAVEUNICA, cor, tamanho, CODBARRAFORN, CODBARRAINT, REFERENCIA, Estoque, CodProdutoUnidade, Unidade," & _
    "codunidade, NomeUnidade, Qtd, IDPreco, CodTabelaPreco, NomeTabelaPreco, PRECOVENDA AS Venda, DestinoProduto, Controle, loja FROM PRECOS_DE_VENDA WHERE (loja = " & CodigoLoja & ") AND (CodTabelaPreco = " & CodTabPreco & ")"
    
    cmd.ActiveConnection = String_Coneccao
    
    cmd.CommandText = StringPadrao & " AND IDGrade=" & IDGradeProduto & " ORDER BY Controle DESC"
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rs.RecordCount > 0 Then
        Set Consulta_Unidades_Produto = rs
    Else
        rs.Close
        cmd.CommandText = "SELECT * FROM TabUnidades WHERE Codigo is null"
        rs.Open cmd, , adOpenStatic, adLockReadOnly
        Set Consulta_Unidades_Produto = rs
    End If
    
Exit Function
Erro:
MsgBox Err.Description
tabeladegrades.Close
End Function
Function set_rstSequenciaDeBusca(cStringConn As String, nLojaAtual As Integer) As Boolean
On Error GoTo skdjskjdsk


Set rstSequenciaDeBusca = ExecutaSQL("select descricao,tipo,campo from Lojas_Sequencia_busca where loja=" & nLojaAtual, cStringConn, True)


If rstSequenciaDeBusca.RecordCount > 0 Then set_rstSequenciaDeBusca = True



Exit Function
skdjskjdsk:
MsgBox Err.Description
Resume Next

End Function


Function MontaSQL_Busca_Itens_Vendidos(cCampoBusca As String, nLojaAtual As Integer, nTabelaDePreco As Integer, cStringConnection As String, rstSequenciaDeBuscaFuncao As ADODB.Recordset) As Variant
On Error GoTo fkdjfkdjk

Dim clStringBusca As New Collection
Dim cStringSQLBasica1 As String
Dim cStringSQLBasica2 As String
Dim cStringSQLBasica3 As String
Dim cStringSQL As String
Dim cStringRetornoBusca As String
'busca pelo codbarraint,codbarraforn,referencia
cStringSQLBasica1 = "SELECT itensgradeproduto.CODIGO as ChaveUnicaCadProduto,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as ChaveUnicaItensGradeproduto,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto where  itenstabelapreco.codigo=" & nTabelaDePreco & " and ? ='" & cCampoBusca & "' AND loja=" & nLojaAtual

'busca pelo codigo do cadproduto
cStringSQLBasica2 = "select *, cadproduto.codigo ChaveUnicaCadProduto, 0 as ChaveUnicaItensGradeproduto from cadproduto where loja=" & nLojaAtual & " and ?=" & cCampoBusca

'busca de campos adicionais
cStringSQLBasica3 = " SELECT     itensgradeproduto.codigo AS ChaveUnicaCadProduto, itensgradeproduto.referencia AS REFERENCIA, itensgradeproduto.chaveunica AS ChaveUnicaItensGradeproduto, " & _
                    "itensgradeproduto.codbarraforn AS CODBARRAFORN, itensgradeproduto.codbarraint AS CODBARRAINT, itensgradeproduto.cor AS Cor," & _
                    "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque " & _
                    "FROM         itensgradeproduto INNER JOIN " & _
                    "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN " & _
                    "ITENSGRADEPRODUTO_BUSCAS_ADICIONAIS ON itensgradeproduto.chaveunica = ITENSGRADEPRODUTO_BUSCAS_ADICIONAIS.CHAVEUNICA " & _
                    "where  itenstabelapreco.codigo=" & nTabelaDePreco & " and ? ='" & cCampoBusca & "' AND loja=" & nLojaAtual




With rstSequenciaDeBuscaFuncao

     .MoveFirst
     While Not .EOF
                If !campo Like "*ITENSGRADEPRODUTO*" Then
                    cStringSQL = Replace(cStringSQLBasica1, "?", !campo)
                ElseIf !campo Like "*CADPRODUTO*" Then
                        cStringSQL = Replace(cStringSQLBasica2, "?", !campo)
                ElseIf !campo Like "*ITENSGRADEPRODUTO_BUSCAS_ADICIONAIS*" Then
                        cStringSQL = Replace(cStringSQLBasica3, "?", !campo)
                End If
                
                clStringBusca.Add cStringSQL
                
               .MoveNext
     Wend

End With


 
Set MontaSQL_Busca_Itens_Vendidos = Split(LocalizaItem_Utilizando_Colection_SQL(clStringBusca, String_Coneccao), "|")


Exit Function
fkdjfkdjk:
MsgBox Err.Description
Resume Next
End Function

Function LocalizaItem_Utilizando_Colection_SQL(clStringSQL As Collection, cStringConn As String) As Variant

On Error GoTo kddfjdk


Dim rstTEMP As New ADODB.Recordset
Dim nChaveUnicaCadProduto As Integer
Dim nChaveUnicaItensGradeProduto As Integer

For i = 1 To clStringSQL.Count
        Set rstTEMP = ExecutaSQL(clStringSQL(i), cStringConn, True)
        With rstTEMP
            If .RecordCount > 0 Then
               nChaveUnicaCadProduto = !ChaveUnicaCadProduto
               nChaveUnicaItensGradeProduto = !ChaveUnicaItensGradeproduto
               Exit For
            End If
        End With

Next

       
LocalizaItem_Utilizando_Colection_SQL = Trim(Str(nChaveUnicaCadProduto)) + "|" + Trim(Str(nChaveUnicaItensGradeProduto))


Exit Function
kddfjdk:
MsgBox Err.Description
Resume Next
End Function


 
