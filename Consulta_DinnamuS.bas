Attribute VB_Name = "Consulta_DinnamuS"
Private String_Coneccao As String

Private Function Set_Coneccao(Str As String) As String
On Error GoTo FalhaStr
    
    If Len(Trim(Str)) > 0 Then
        String_Coneccao = Str
    End If

Exit Function
FalhaStr:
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
                                cmd.CommandText = StringPadrao & " AND (Controle='P') AND (IDProduto ='" & CadProduto!CHAVEUNICA & "') AND Controle='P'"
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

