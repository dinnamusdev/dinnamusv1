Attribute VB_Name = "mod2"
Private dDao As New DAO_DinnamuS.conexao
Public Function IniciarMigracao()

dDao.AbrirConexaoUniversal True

dDao.ExecutaSQL ("delete Migracao_Mercadao")
dDao.ExecutaSQL ("delete Migracao_Mercadao_preco")
dDao.ExecutaSQL ("delete Migracao_Mercadao_preco_custo")

dDao.IniciarTransaction

MigrarMercadao_PreCadproduto

MigrarMercadao_PreCadproduto_Preco

MigrarMercadao_PreCadproduto_Preco_Custo

dDao.GravarTransacao

dDao.FechaConexaoUniversal True, True

End Function


Private Function MigrarMercadao_PreCadproduto()
Dim cString As String

Dim vrLinhas As Variant
cString = LerArquivo("D:\DTI\bancos\mercadao\produto_cad2.TXT")

vrLinhas = Split(cString, vbCr)

For i = 0 To UBound(vrLinhas) - 1
    Debug.Print Replace(vrLinhas(i), vbLf, "")
    
    If Len(Trim(vrLinhas(i))) > 1 Then
       InserirLinha CStr(vrLinhas(i))
    End If
Next


End Function

Private Function InserirLinha(cString As String)

Dim cItem As String, cCodigoBarra As String, cRef As String, cCodArtigo As String, cArtigo As String
Dim cCodigoSetor As String, cSetor As String, cCodigoMarca As String, cMarca As String
Dim cStringSQL As String

cItem = Mid(cString, 1, 5)
cCodigoBarra = Mid(cString, 6, 17)
cRef = Mid(cString, 39, 45)
cCodArtigo = Mid(cString, 86, 5)
cArtigo = Mid(cString, 92, 30)
cCodigoSetor = Mid(cString, 123, 4)
cSetor = Mid(cString, 128, 30)
cCodigoMarca = Mid(cString, 159, 4)
cMarca = Mid(cString, 164, 40)
cStringSQL = "INSERT INTO Migracao_Mercadao " & _
                      "(item, codbarra, nome, codigoartigo, artigo, codigosetor, setor, codigomarca, marca) " & _
                      "VALUES     ('" & cItem & "','" & cCodigoBarra & "','" & Replace(cRef, "'", " ") & "','" & cCodArtigo & "','" & cArtigo & "','" & cCodigoSetor & "','" & cSetor & "','" & cCodigoMarca & "','" & cMarca & "')"

dDao.ExecutaSQL cStringSQL

Debug.Print cRef

End Function


Private Function MigrarMercadao_PreCadproduto_Preco()
Dim cString As String

Dim vrLinhas As Variant
cString = LerArquivo("D:\DTI\bancos\mercadao\produto_cad_preco_venda.TXT")

vrLinhas = Split(cString, vbCr)

For i = 0 To UBound(vrLinhas) - 1
    Debug.Print Replace(vrLinhas(i), vbLf, "")
    
    If Len(Trim(vrLinhas(i))) > 1 Then
       InserirLinha_Preco CStr(vrLinhas(i))
    End If
Next


End Function



Private Function InserirLinha_Preco(cString As String)
Dim cItem As String
Dim nPreco As Currency
Dim cUnidade As String

cItem = Mid(cString, 7, 5)

nPreco = CCur(Mid(cString, 121, 14))

cUnidade = Mid(cString, 13, 5)

dDao.ExecutaSQL "INSERT INTO Migracao_Mercadao_Preco " & _
                      "(item, UN, PRECO) " & _
                    "VALUES     ('" & cItem & "','" & cUnidade & "'," & Replace(nPreco, ",", ".") & ")"

End Function


Private Function MigrarMercadao_PreCadproduto_Preco_Custo()
Dim cString As String

Dim vrLinhas As Variant
cString = LerArquivo("D:\DTI\bancos\mercadao\produto_preço_custo.TXT")

vrLinhas = Split(cString, vbCr)

For i = 0 To UBound(vrLinhas) - 1
    Debug.Print Replace(vrLinhas(i), vbLf, "")
    
    If Len(Trim(vrLinhas(i))) > 1 Then
       InserirLinha_Preco_custo CStr(vrLinhas(i))
    End If
Next


End Function


Private Function InserirLinha_Preco_custo(cString As String)
Dim cItem As String
Dim nPreco As Currency
Dim cUnidade As String

cItem = Mid(cString, 7, 5)

nPreco = CCur(Mid(cString, 30, 13))



dDao.ExecutaSQL "INSERT INTO Migracao_Mercadao_Preco_custo " & _
                      "(item,  custo) " & _
                    "VALUES     ('" & cItem & "'," & Replace(nPreco, ",", ".") & ")"

End Function


