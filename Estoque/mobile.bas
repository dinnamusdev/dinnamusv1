Attribute VB_Name = "Module1"
Private dDao As New DAO_DinnamuS.Conexao
Public Function GerarArquivosSinc(cCaminho As String, nGrupo As Integer, nSubGrupo As Integer, nFabricante As Integer, nFornecedor As Integer) As Boolean
On Error GoTo skdjskj

dDao.AbrirConexaoUniversal True

GerarArquivosSinc = GerarArquivosSincAcao(cCaminho, RetornaCodigoLojaMatriz, nGrupo, nSubGrupo, nFabricante, nFornecedor)

dDao.FechaConexaoUniversal , True


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Function GerarArquivosSincAcao(cCaminho As String, nLoja As Integer, nGrupo As Integer, nSubGrupo As Integer, nFabricante As Integer, nFornecedor As Integer) As Boolean
On Error GoTo skdjskj

Dim cConteudo As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.Gerar_ResultSet_Editaval("select sigla,nome,senha from usuario", adOpenStatic, adLockOptimistic)

cConteudo = GerarConteudoArquivoSinc(rstTmp, "usuario")
DoEvents
EscreverLog "Gerando arquivo de usuarios...", True

If Len(Trim(Dir("usuario.din"))) > 0 Then
    Kill "usuario.din"
End If

If GravaArquivoComConteudo("usuario.din", cConteudo) Then
   EscreverLog "OK" & vbCrLf, False
Else
   EscreverLog "Falha" & vbCrLf, False
End If
Dim cSQL As String
Dim cClausulaWhere As String
cClausulaWhere = IIf(nGrupo > 0, " and  cp.grupo=" & nGrupo, "") & _
IIf(nSubGrupo > 0, " and  cp.subgrupo=" & nSubGrupo, "") & _
IIf(nFabricante > 0, " and  cp.fabricante=" & nFabricante, "") & _
IIf(nFornecedor > 0, " and  cp.chaveunica in (select fp.codigo from forneceproduto fp  inner join fornecedores f on fp.codigoforn=f.idunico where f.codigo=" & nFornecedor & " )", "")

cSQL = "select cp.chaveunica,cp.codigo,cp.nome from cadproduto cp where cp.loja=" & nLoja & cClausulaWhere

Set rstTmp = dDao.Gerar_ResultSet_Editaval(cSQL, adOpenStatic, adLockOptimistic)

EscreverLog "Gerando arquivo de produtos...", False

cConteudo = GerarConteudoArquivoSinc(rstTmp, "cadproduto")

If Len(Trim(Dir("cadproduto.din"))) > 0 Then
    Kill "cadproduto.din"
End If


If GravaArquivoComConteudo("cadproduto.din", cConteudo) Then
   EscreverLog "OK" & vbCrLf, False
Else
   EscreverLog "Falha" & vbCrLf, False
End If

Set rstTmp = dDao.Gerar_ResultSet_Editaval("select ig.chaveunica,ig.codigo,ig.codbarraint,ig.codbarraforn,referencia from itensgradeproduto ig where ig.codigo in (select cp.chaveunica from cadproduto cp where cp.loja=" & nLoja & cClausulaWhere & ")", adOpenStatic, adLockOptimistic)

EscreverLog "Gerando arquivo de grade...", False

cConteudo = GerarConteudoArquivoSinc(rstTmp, "itensgradeproduto")
DoEvents

If Len(Trim(Dir("itensgradeproduto.din"))) > 0 Then
    Kill "itensgradeproduto.din"
End If


If GravaArquivoComConteudo("itensgradeproduto.din", cConteudo) Then
   EscreverLog "OK" & vbCrLf, False
Else
   EscreverLog "Falha" & vbCrLf, False
End If

Set rstTmp = dDao.Gerar_ResultSet_Editaval("select * from itensgradeproduto_busca_extra where codigo_grade in (select chaveunica from itensgradeproduto where codigo in (select cp.chaveunica from cadproduto cp where cp.loja=" & nLoja & cClausulaWhere & "))", adOpenStatic, adLockOptimistic)

EscreverLog "Gerando arquivo de referências adicionais ...", False

cConteudo = GerarConteudoArquivoSinc(rstTmp, "itensgradeproduto_busca_extra")
DoEvents

If Len(Trim(Dir("itensgradeproduto_busca_extra.din"))) > 0 Then
    Kill "itensgradeproduto_busca_extra.din"
End If


If GravaArquivoComConteudo("itensgradeproduto_busca_extra.din", cConteudo) Then
   EscreverLog "OK" & vbCrLf, False
Else
   EscreverLog "Falha" & vbCrLf, False
End If


Set rstTmp = dDao.Gerar_ResultSet_Editaval("select CodigoFilial,CodigoLoja,NomeFilial from filial where codigoloja=" & nLoja, adOpenStatic, adLockOptimistic)

EscreverLog "Gerando arquivo de filiais...", False

cConteudo = GerarConteudoArquivoSinc(rstTmp, "filial")
DoEvents

If Len(Trim(Dir("filial.din"))) > 0 Then
    Kill "filial.din"
End If


If GravaArquivoComConteudo("filial.din", cConteudo) Then
   EscreverLog "OK" & vbCrLf, False
Else
   EscreverLog "Falha" & vbCrLf, False
End If



Set rstTmp = dDao.Gerar_ResultSet_Editaval("select Codigo,Nome from Lojas where codigo=" & nLoja, adOpenStatic, adLockOptimistic)

EscreverLog "Gerando arquivo de Lojas...", False

cConteudo = GerarConteudoArquivoSinc(rstTmp, "lojas")
DoEvents

If Len(Trim(Dir("lojas.din"))) > 0 Then
    Kill "lojas.din"
End If


If GravaArquivoComConteudo("lojas.din", cConteudo) Then
   EscreverLog "OK" & vbCrLf, False
Else
   EscreverLog "Falha" & vbCrLf, False
End If



EscreverLog "Copiando arquivos...."

If CopiarArquivosSincronismo(cCaminho) Then
    EscreverLog "OK" & vbCrLf, False
Else
   EscreverLog "Falha" & vbCrLf, False
End If

GerarArquivosSincAcao = True

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function


Function EscreverLog(cString As String, Optional bLimpar As Boolean)
On Error GoTo skdjsk


If bLimpar Then
   frmMobileGerarSinc.txtMSGSinc = ""
End If

frmMobileGerarSinc.txtMSGSinc = frmMobileGerarSinc.txtMSGSinc & cString

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function CopiarArquivosSincronismo(cCaminhoDestino As String) As Boolean
On Error GoTo skdjaksj

Copia_de_Arquivo cCaminhoDestino, "usuario.din", frmMobileGerarSinc.hwnd, True

Copia_de_Arquivo cCaminhoDestino, "cadproduto.din", frmMobileGerarSinc.hwnd, True

Copia_de_Arquivo cCaminhoDestino, "itensgradeproduto.din", frmMobileGerarSinc.hwnd, True

Copia_de_Arquivo cCaminhoDestino, "itensgradeproduto_busca_extra.din", frmMobileGerarSinc.hwnd, True

Copia_de_Arquivo cCaminhoDestino, "filial.din", frmMobileGerarSinc.hwnd, True

Copia_de_Arquivo cCaminhoDestino, "lojas.din", frmMobileGerarSinc.hwnd, True

CopiarArquivosSincronismo = True

Exit Function
skdjaksj:
MsgBox Err.Description
End Function



Function GerarConteudoArquivoSinc(rstDados As ADODB.Recordset, cNomeTabela As String) As String
On Error GoTo skdjsk
Dim clRetorno As Collection
Dim clDados As New Collection
Dim cStringSQLValores As String
Dim cStringSQLCampos As String

With rstDados
     If .RecordCount > 0 Then
        frmMobileGerarSinc.pbGerarArquivos.Value = 1

        frmMobileGerarSinc.pbGerarArquivos.Max = .RecordCount
        .MoveFirst
        While Not .EOF
                    DoEvents
                    Set clDados = MontaStringInsert(rstDados, cNomeTabela, True)
                    
                    cStringSQLValores = cStringSQLValores & clDados(2) & ";" & vbCrLf
                    
                                        
                    If Len(Trim(cStringSQLCampos)) = 0 Then
                       cStringSQLCampos = clDados(1)
                    End If
                    
                    frmMobileGerarSinc.pbGerarArquivos.Value = .AbsolutePosition
                    
                   .MoveNext
        Wend
     End If
End With


GerarConteudoArquivoSinc = cStringSQLCampos & ";" & vbCrLf & cStringSQLValores

Exit Function
skdjsk:
MsgBox Err.Description
Resume Next
End Function


Function MontaStringInsert(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, Optional bIgnorarInstrucaoInsert As Boolean) As Collection
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String
Dim clDados As New Collection



cStrngInsert1 = "insert into " & cNomeTabelaInsert

Dim cCampo As String

For i = 0 To rstOrigemDosDados.Fields.Count - 1
          
    cStringInsert2 = cStringInsert2 & rstOrigemDosDados.Fields(i).Name
    
    If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
       rstOrigemDosDados.Fields(i).Type = adChar Or _
       rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
       rstOrigemDosDados.Fields(i).Type = adDate Or _
       rstOrigemDosDados.Fields(i).Type = adDBDate Or _
       rstOrigemDosDados.Fields(i).Type = adDBTime Or _
       rstOrigemDosDados.Fields(i).Type = adLongVarChar Or _
       rstOrigemDosDados.Fields(i).Type = adDBTime Or _
       rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
       If rstOrigemDosDados.Fields(i).Type = 135 Then
          cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
       Else
          cCampo = "'" & Replace(IIf(IsNull(rstOrigemDosDados.Fields(i).Value), "", rstOrigemDosDados.Fields(i).Value), "'", "") & "'"
       End If
    Else
         If IsNull(rstOrigemDosDados.Fields(i).Value) Then
            cCampo = "Null"
         Else
            If rstOrigemDosDados.Fields(i).Type = adBoolean Then
               cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
            Else
               If rstOrigemDosDados.Fields(i).Type = adCurrency Or rstOrigemDosDados.Fields(i).Type = adDouble Or rstOrigemDosDados.Fields(i).Type = adDecimal Then  'troca a (,) pelo (.)
                  cCampo = Replace(rstOrigemDosDados.Fields(i).Value, ",", ".")
               Else
                  cCampo = rstOrigemDosDados.Fields(i).Value
               End If
            End If
         End If
       
    End If
    
    cStringInsert3 = cStringInsert3 & cCampo
    If i < rstOrigemDosDados.Fields.Count - 1 Then ' colocar o separadores
        cStringInsert2 = cStringInsert2 & ","
        cStringInsert3 = cStringInsert3 & ","
    End If

Next

If Right(Trim(cStringInsert2), 1) = "," Then
  cStringInsert2 = Left(cStringInsert2, Len(cStringInsert2) - 1)
End If

If Right(Trim(cStringInsert3), 1) = "," Then
  cStringInsert3 = Left(cStringInsert3, Len(cStringInsert3) - 1)
End If

If Not bIgnorarInstrucaoInsert Then
   clDados.Add cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & Replace(Replace(Replace(cStringInsert3, vbCr, ""), vbLf, ""), vbCrLf, "") & " )"
  'cStringSQLValores = Replace(Replace(Replace(cStringInsert3, vbCr, ""), vbLf, ""), vbCrLf, "")
Else
   clDados.Add cStringInsert1 & " ( " & cStringInsert2 & ") values "
   clDados.Add "( " & Replace(Replace(Replace(cStringInsert3, vbCr, ""), vbLf, ""), vbCrLf, "") & " )"
End If

Set MontaStringInsert = clDados

Exit Function

dsdskds:
MsgBox Err.Description
Resume Next

End Function



