VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ComissaoVendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private daoDinnamus As New DAO_DinnamuS.Conexao
Public vo_ComissaoUI As New VO_Comissao

Function PerfilComissao_AlterarPercentual_GrupoServico(nCodigoPerfil As Integer, nCodigoGrupo As Integer, nPercentual As Currency, bPropagarPercentuais As Boolean) As Boolean
On Error GoTo kdjskj
Dim bRetornoAcao As Boolean
daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_AlterarPercentual_GrupoServico_ACAO(nCodigoPerfil, nCodigoGrupo, nPercentual, bPropagarPercentuais)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao_AlterarPercentual_GrupoServico = bRetornoAcao

Exit Function
kdjskj:
MsgBox Err.Description

End Function
Private Function PerfilComissao_AlterarPercentual_GrupoServico_ACAO(nCodigoPerfil As Integer, nCodigoGrupo As Integer, nPercentual As Currency, bPropagarPercentuais As Boolean) As Boolean
On Error GoTo kdjskj

If Not daoDinnamus.ExecutaSQL(PerfilComissao_AlterarComissaoServico_SQL(nCodigoPerfil, nCodigoGrupo, nPercentual)) Then Exit Function

If bPropagarPercentuais Then
   If Not daoDinnamus.ExecutaSQL(PerfilComissao_AtualizarPercentuaisVendedor_Servico_SQL(nCodigoPerfil, nPercentual, nCodigoGrupo)) Then Exit Function
   If Not daoDinnamus.ExecutaSQL(PerfilComissao_SincronizaGrupoPerfilModulo_Vendedor_Servico_SQL(nCodigoPerfil, nPercentual, nCodigoGrupo)) Then Exit Function
End If
PerfilComissao_AlterarPercentual_GrupoServico_ACAO = True

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Function PerfilComissao_AlterarPercentual_GrupoProduto(nCodigoPerfil As Integer, nCodigoGrupo As Integer, nPercentual As Currency, bPropagarPercentuais As Boolean) As Boolean
On Error GoTo kdjskj
Dim bRetornoAcao As Boolean
daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_AlterarPercentual_GrupoProduto_ACAO(nCodigoPerfil, nCodigoGrupo, nPercentual, bPropagarPercentuais)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao_AlterarPercentual_GrupoProduto = bRetornoAcao

Exit Function
kdjskj:
MsgBox Err.Description

End Function
Private Function PerfilComissao_AlterarPercentual_GrupoProduto_ACAO(nCodigoPerfil As Integer, nCodigoGrupo As Integer, nPercentual As Currency, bPropagarPercentuais As Boolean) As Boolean
On Error GoTo kdjskj

If Not daoDinnamus.ExecutaSQL(PerfilComissao_AlterarComissaoGrupo_SQL(nCodigoPerfil, nCodigoGrupo, nPercentual)) Then Exit Function

If bPropagarPercentuais Then
   If Not daoDinnamus.ExecutaSQL(PerfilComissao_AtualizarPercentuaisVendedor_Produto_SQL(nCodigoPerfil, nPercentual, nCodigoGrupo)) Then Exit Function
   If Not daoDinnamus.ExecutaSQL(PerfilComissao_SincronizaGrupoPerfilModulo_Vendedor_Grupo_SQL(nCodigoPerfil, nPercentual, nCodigoGrupo)) Then Exit Function
End If
PerfilComissao_AlterarPercentual_GrupoProduto_ACAO = True

Exit Function
kdjskj:
MsgBox Err.Description

End Function


Function PerfilComissao(pfcPerfilComissao As VO_Comissao) As Boolean
On Error GoTo sdjskj
Dim bRetornoAcao As Boolean

daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_ACAO(pfcPerfilComissao)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao = bRetornoAcao

Exit Function
sdjskj:
MsgBox Err.Description

End Function
Private Function PerfilComissao_ACAO(pfcPerfilComissao As VO_Comissao) As Boolean
On Error GoTo sdksdjsk
Dim nCodigoPerfil As Integer
 
If Not daoDinnamus.ExecutaSQL(PerfilComissaoIncluir_SQL(pfcPerfilComissao)) Then Exit Function
 
nCodigoPerfil = daoDinnamus.GerarResultSet(PerfilComissaoProxCodigo_SQL())!ProxCodigo
 
If nCodigoPerfil = 0 Then Exit Function
 
If Not daoDinnamus.ExecutaSQL(PerfilComissao_IncluirPercentuaisGrupoProduto_SQL(nCodigoPerfil)) Then Exit Function
 
If Not daoDinnamus.ExecutaSQL(PerfilComissao_IncluirPercentuaisGrupoServico_SQL(nCodigoPerfil)) Then Exit Function
 
PerfilComissao_ACAO = True

Exit Function
sdksdjsk:
MsgBox Err.Description


End Function
Private Function PerfilComissaoProxCodigo_SQL() As String
Dim cStringSQL As String

cStringSQL = "select case when max(CodPerfilComissao) is null then 0 else max(CodPerfilComissao) end ProxCodigo from PerfilComissao with (XLOCK)"
  

PerfilComissaoProxCodigo_SQL = cStringSQL
  
  Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(vbCrLf, 4) & "PerfilComissaoProxCodigo_SQL", vbInformation
End Function
Private Function PerfilComissaoIncluir_SQL(pfcPerfilComissao As VO_Comissao) As String
  On Error GoTo dkjskdjsk
  
  
Dim cStringSQL As String

cStringSQL = "insert into PerfilComissao(NomePerfilComissao,Loja) values (" & _
            "'" & pfcPerfilComissao.NomePerfilComissao & "'," & pfcPerfilComissao.Loja & ")"
  

PerfilComissaoIncluir_SQL = cStringSQL
  
  Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissaoIncluir_SQL", vbInformation
End Function


Private Function PerfilComissao_IncluirPercentuaisGrupoServico_SQL(nCodPerfilComissao As Integer) As String
  On Error GoTo dkjskdjsk
  
  Dim cStringSQL As String
  
  cStringSQL = "insert into PerfilComissao_Servico(CodPerfilComissao,CodigoGrupo,Percentual)  (" & _
               "select " & nCodPerfilComissao & " CodPerfilComissao, GrupoServico.Codigo , 0 Percentual from grupoServico " & _
               "where not gruposervico.Codigo in ( " & _
               "select PFC_P.CodigoGrupo from PerfilComissao_Servico PFC_P " & _
               "inner join PerfilComissao PFC on PFC.CodPerfilComissao=PFC_P.CodPerfilComissao " & _
               "inner join GrupoServico G on G.Codigo=PFC_P.CodigoGrupo and G.Loja=PFC.Loja " & _
               "Where PFC.CodPerfilComissao = " & nCodPerfilComissao & " ))"

PerfilComissao_IncluirPercentuaisGrupoServico_SQL = cStringSQL
  
  Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_IncluirPercentuaisGrupoServico_SQL", vbInformation


End Function

Private Function PerfilComissao_IncluirPercentuaisGrupoProduto_SQL(nCodPerfilComissao As Integer) As String
  On Error GoTo dkjskdjsk
  
  Dim cStringSQL As String
  
  cStringSQL = "insert into PerfilComissao_Produto(CodPerfilComissao,CodigoGrupo,Percentual)  (" & _
               "select " & nCodPerfilComissao & " CodPerfilComissao, Grupo.Codigo , 0 Percentual from grupo " & _
               "where not grupo.Codigo in ( " & _
               "select PFC_P.CodigoGrupo from PerfilComissao_Produto PFC_P " & _
               "inner join PerfilComissao PFC on PFC.CodPerfilComissao=PFC_P.CodPerfilComissao " & _
               "inner join Grupo G on G.Codigo=PFC_P.CodigoGrupo and G.Loja=PFC.Loja " & _
               "Where PFC.CodPerfilComissao = " & nCodPerfilComissao & " ))"

PerfilComissao_IncluirPercentuaisGrupoProduto_SQL = cStringSQL
  
  Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_IncluirPercentuaisGrupoProduto", vbInformation


End Function
Function PerfilComissao_AtualizaPerfilComissaoGrupoProduto(nCodigoPerfilComissao As Integer) As Boolean
On Error GoTo dkjskdjsk

Dim bRetorno As Boolean

daoDinnamus.AbrirConexaoUniversal

bRetorno = PerfilComissao_AtualizaPerfilComissaoGrupoProduto_ACAO(nCodigoPerfilComissao)

daoDinnamus.FechaConexaoUniversal bRetorno

PerfilComissao_AtualizaPerfilComissaoGrupoProduto = bRetorno

Exit Function

dkjskdjsk:
MsgBox Err.Description
End Function
Private Function PerfilComissao_AtualizaPerfilComissaoGrupoProduto_ACAO(nCodigoPerfilComissao As Integer) As Boolean
On Error GoTo dkjskdjsk


If Not daoDinnamus.ExecutaSQL(PerfilComissao_IncluirPercentuaisGrupoProduto_SQL(nCodigoPerfilComissao)) Then Exit Function

PerfilComissao_AtualizaPerfilComissaoGrupoProduto_ACAO = True

Exit Function

dkjskdjsk:
MsgBox Err.Description
End Function
'==

Function PerfilComissao_AtualizaPerfilComissaoGrupoServico(nCodigoPerfilComissao As Integer) As Boolean
On Error GoTo dkjskdjsk

Dim bRetorno As Boolean

daoDinnamus.AbrirConexaoUniversal

bRetorno = PerfilComissao_AtualizaPerfilComissaoGrupoServico_ACAO(nCodigoPerfilComissao)

daoDinnamus.FechaConexaoUniversal bRetorno

PerfilComissao_AtualizaPerfilComissaoGrupoServico = bRetorno

Exit Function

dkjskdjsk:
MsgBox Err.Description
End Function
Private Function PerfilComissao_AtualizaPerfilComissaoGrupoServico_ACAO(nCodigoPerfilComissao As Integer) As Boolean
On Error GoTo dkjskdjsk


If Not daoDinnamus.ExecutaSQL(PerfilComissao_IncluirPercentuaisGrupoServico_SQL(nCodigoPerfilComissao)) Then Exit Function

PerfilComissao_AtualizaPerfilComissaoGrupoServico_ACAO = True

Exit Function

dkjskdjsk:
MsgBox Err.Description
End Function
Function PerfilComissao_ListaPercentuaisGrupoProd(nCodigoPerfil As Integer) As String
On Error GoTo dkjskdjsk

Dim cStringSQL As String

cStringSQL = "select G.Codigo, G.Descricao ,PFC_P.Percentual from PerfilComissao_Produto PFC_P " & _
            "inner join PerfilComissao PFC on PFC.CodPerfilComissao=PFC_P.CodPerfilComissao " & _
            "inner join Grupo G on G.Codigo=PFC_P.CodigoGrupo and G.Loja=PFC.Loja " & _
            "Where PFC.CodPerfilComissao = " & nCodigoPerfil
 
PerfilComissao_ListaPercentuaisGrupoProd = cStringSQL

Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ListaPercentuaisGrupoProd", vbInformation

End Function


Function PerfilComissao_ListaPercentuaisGrupoServ(nCodigoPerfil As Integer) As String
On Error GoTo dkjskdjsk

Dim cStringSQL As String

cStringSQL = "select G.Codigo, G.Nome Descricao ,PFC_P.Percentual from PerfilComissao_Servico PFC_P " & _
            "inner join PerfilComissao PFC on PFC.CodPerfilComissao=PFC_P.CodPerfilComissao " & _
            "inner join GrupoServico G on G.Codigo=PFC_P.CodigoGrupo and G.Loja=PFC.Loja " & _
            "Where PFC.CodPerfilComissao = " & nCodigoPerfil
 
PerfilComissao_ListaPercentuaisGrupoServ = cStringSQL

Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ListaPercentuaisGrupoServ", vbInformation

End Function

Private Function PerfilComissao_AlterarComissaoGrupo_SQL(nCodigoPerfil As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "update PerfilComissao_Produto set Percentual=" & Replace(nPercentual, ",", ".") & " where CodPerfilComissao=" & nCodigoPerfil & " and CodigoGrupo=" & nCodigoGrupo
 

PerfilComissao_AlterarComissaoGrupo_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_AlterarComissaoGrupo", vbInformation
End Function

Private Function PerfilComissao_AlterarComissaoServico_SQL(nCodigoPerfil As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "update PerfilComissao_Servico set Percentual=" & Replace(nPercentual, ",", ".") & " where CodPerfilComissao=" & nCodigoPerfil & " and CodigoGrupo=" & nCodigoGrupo
 

PerfilComissao_AlterarComissaoServico_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_AlterarComissaoServico", vbInformation
End Function

Function PerfilComissao_Excluir(nCodigoPerfil As Integer) As Boolean
On Error GoTo kdjskj
Dim bRetornoAcao As Boolean
daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_Excluir_Acao(nCodigoPerfil)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao_Excluir = bRetornoAcao

Exit Function
kdjskj:
MsgBox Err.Description

End Function
Private Function PerfilComissao_Excluir_Acao(nCodigoPerfil As Integer) As Boolean
On Error GoTo kdjskj
 
If Not daoDinnamus.ExecutaSQL(PerfilComissao_Excluir_SQL(nCodigoPerfil)) Then Exit Function

PerfilComissao_Excluir_Acao = True

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Private Function PerfilComissao_Excluir_SQL(nCodigoPerfil As Integer) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "delete from PerfilComissao_Produto where CodPerfilComissao=" & nCodigoPerfil & " ; " & _
             "delete from PerfilComissao_Servico where CodPerfilComissao=" & nCodigoPerfil & " ; " & _
             "delete from PerfilComissao         where CodPerfilComissao=" & nCodigoPerfil

 

PerfilComissao_Excluir_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_Excluir_SQL", vbInformation
End Function


Function PerfilComissao_ImportaPerfilParaVendedor(nCodigoVendedor As Long, nCodPerfilComissao As Integer, nCodigoModulo As Integer) As Boolean
On Error GoTo dsjdkja

Dim bRetornoAcao As Boolean

daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_ImportaPerfilParaVendedor_ACAO(nCodigoVendedor, nCodPerfilComissao, nCodigoModulo)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao_ImportaPerfilParaVendedor = bRetornoAcao

Exit Function
dsjdkja:
MsgBox Err.Description

End Function
 
Private Function PerfilComissao_ImportaPerfilParaVendedor_ACAO(nCodigoVendedor As Long, nCodPerfilComissao As Integer, nCodModulo As Integer) As Boolean
On Error GoTo dsjdkja

Dim nCodPerfilComissaoModulo As Integer

If Not daoDinnamus.ExecutaSQL(PerfilComissao_ImportaPerfilParaVendedorComissaoModulo_SQL(nCodigoVendedor, nCodPerfilComissao, nCodModulo)) Then Exit Function

nCodPerfilComissaoModulo = daoDinnamus.GerarResultSet(PerfilComissao_ImportaPerfilParaVendedor_RetornoPerfilComisaoModulo_SQL(nCodigoVendedor, nCodPerfilComissao, nCodModulo))!CodPerfilComissaoModulo

If nCodPerfilComissaoModulo = 0 Then Exit Function

If Not daoDinnamus.ExecutaSQL(PerfilComissao_ImportaPerfilParaVendedor_GrupoProdutoServico_SQL(nCodPerfilComissaoModulo, nCodPerfilComissao)) Then Exit Function
 
PerfilComissao_ImportaPerfilParaVendedor_ACAO = True

Exit Function
dsjdkja:
MsgBox Err.Description

End Function

Private Function PerfilComissao_ImportaPerfilParaVendedor_GrupoProdutoServico_SQL(nCodigoPerfilComissaoModulo As Integer, nCodigoPerfil As Integer) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "insert into Vendedor_grupo_produto(CodPerfilComissaoModulo,CodigoGrupo,Loja,Percentual) " & _
              "(" & _
              "select " & nCodigoPerfilComissaoModulo & ",PC_P.CodigoGrupo,PC.Loja, PC_P.Percentual from PerfilComissao_Produto PC_P " & _
              " inner join PerfilComissao PC on PC.CodPerfilComissao=PC_P.CodPerfilComissao " & _
              " where PC_P.CodPerfilComissao=" & nCodigoPerfil & _
              ")  " & _
              " ; " & _
               "insert into Vendedor_grupo_Servico(CodPerfilComissaoModulo,CodigoGrupo,Loja,Percentual) " & _
              "(" & _
              "select " & nCodigoPerfilComissaoModulo & ",PC_S.CodigoGrupo, PC.Loja,PC_S.Percentual from PerfilComissao_Servico PC_S " & _
              " inner join PerfilComissao PC on PC.CodPerfilComissao=PC_S.CodPerfilComissao " & _
              " where PC_S.CodPerfilComissao=" & nCodigoPerfil & _
              ") "
              
              
 

PerfilComissao_ImportaPerfilParaVendedor_GrupoProdutoServico_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ImportaPerfilParaVendedor_GrupoProdutoServico_SQL", vbInformation
End Function
Private Function PerfilComissao_ImportaPerfilParaVendedorComissaoModulo_SQL(nCodigoVendedor As Long, nCodigoPerfil As Integer, nCodigoModulo As Integer) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "insert into Vendedor_ComissaoPerfilModulo(CodVendedor,CodModulo,CodPerfilComissao) values (" & _
                                            nCodigoVendedor & "," & nCodigoModulo & "," & nCodigoPerfil & ")"

PerfilComissao_ImportaPerfilParaVendedorComissaoModulo_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ImportaPerfilParaVendedor_SQL", vbInformation
End Function

Private Function PerfilComissao_ImportaPerfilParaVendedor_RetornoPerfilComisaoModulo_SQL(nCodigoVendedor As Long, nCodigoPerfil As Integer, nCodigoModulo As Integer) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "select CodPerfilComissaoModulo from Vendedor_ComissaoPerfilModulo where codVendedor=" & nCodigoVendedor & " and CodPerfilComissao=" & nCodigoPerfil & " and CodModulo=" & nCodigoModulo

PerfilComissao_ImportaPerfilParaVendedor_RetornoPerfilComisaoModulo_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ImportaPerfilParaVendedor_RetornoPerfilComisaoModulo_SQL", vbInformation
End Function


Function PerfilComissao_ListaPercentuaisGrupoServ_Vendedor(nCodPerfilComissaoModulo As Integer) As String
On Error GoTo dkjskdjsk

Dim cStringSQL As String

cStringSQL = "select G.Codigo, G.Nome Descricao ,PC_SV.Percentual from Vendedor_Grupo_Servico PC_SV " & _
            "inner join GrupoServico G on G.Codigo=PC_SV.CodigoGrupo and G.Loja=PC_SV.Loja " & _
            "Where PC_SV.CodPerfilComissaoModulo= " & nCodPerfilComissaoModulo
 
PerfilComissao_ListaPercentuaisGrupoServ_Vendedor = cStringSQL

Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ListaPercentuaisGrupoServ_Vendedor", vbInformation

End Function
Function PerfilComissao_ListaPercentuaisGrupoProd_Vendedor(nCodPerfilComissaoModulo As Integer) As String
On Error GoTo dkjskdjsk

Dim cStringSQL As String

cStringSQL = "select G.Codigo, G.Descricao ,PC_PV.Percentual from Vendedor_Grupo_Produto PC_PV " & _
            "inner join Grupo G on G.Codigo=PC_PV.CodigoGrupo and G.Loja=PC_PV.Loja " & _
            "Where PC_PV.CodPerfilComissaoModulo= " & nCodPerfilComissaoModulo
 
PerfilComissao_ListaPercentuaisGrupoProd_Vendedor = cStringSQL

Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ListaPercentuaisGrupoProd_Vendedor", vbInformation

End Function

Function PerfilComissao_RemoverPerfilVendedor(nCodigoVendedor As Integer) As Boolean
On Error GoTo kdjsdksj
Dim bRetornoAcao As Boolean
daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_RemoverPerfilVendedor_Acao(nCodigoVendedor)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao_RemoverPerfilVendedor = bRetornoAcao

Exit Function
kdjsdksj:
MsgBox Err.Description
End Function

Private Function PerfilComissao_RemoverPerfilVendedor_Acao(nCodPerfilComissaoModulo As Integer) As Boolean
On Error GoTo kdjsdksj

If Not daoDinnamus.ExecutaSQL(PerfilComissao_RemoverPerfilVendedor_LimparDadosComissaoVendedor_SQL(nCodPerfilComissaoModulo)) Then Exit Function

PerfilComissao_RemoverPerfilVendedor_Acao = True

Exit Function
kdjsdksj:
MsgBox Err.Description
End Function

Private Function PerfilComissao_RemoverPerfilVendedor_LimparDadosComissaoVendedor_SQL(nCodPerfilComissaoModulo As Integer) As String
On Error GoTo kdjsdksj
Dim cStringSQL As String

cStringSQL = "delete from Vendedor_grupo_produto where CodPerfilComissaoModulo=" & nCodPerfilComissaoModulo & _
             " ; " & _
             "delete from Vendedor_grupo_Servico where CodPerfilComissaoModulo=" & nCodPerfilComissaoModulo & _
             " ; " & _
             "Delete from Vendedor_ComissaoPerfilModulo where CodPerfilComissaoModulo=" & nCodPerfilComissaoModulo
 

PerfilComissao_RemoverPerfilVendedor_LimparDadosComissaoVendedor_SQL = cStringSQL

Exit Function
kdjsdksj:
MsgBox Err.Description
End Function

Function PerfilComissao_RetornaCodPerfilComissaoVendedor(nCodVendedor As Integer) As Integer
On Error GoTo sjdsjdks
Dim nCodPerfilComissaoVendedor As Integer
 
nCodPerfilComissaoVendedor = PerfilComissao_RetornaCodPerfilComissaoVendedor_ACAO(nCodVendedor)

PerfilComissao_RetornaCodPerfilComissaoVendedor = nCodPerfilComissaoVendedor

Exit Function
sjdsjdks:
MsgBox Err.Description

End Function

Private Function PerfilComissao_RetornaCodPerfilComissaoVendedor_ACAO(nCodVendedor As Integer) As Integer
On Error GoTo sjdsjdks

daoDinnamus.AbrirConexaoUniversal True

PerfilComissao_RetornaCodPerfilComissaoVendedor_ACAO = daoDinnamus.GerarResultSet("select case when CodPerfilComissao is null then 0 else CodPerfilComissao end CodPerfilComissao from vendedor where chaveunica=" & nCodVendedor)!CodPerfilComissao

daoDinnamus.FechaConexaoUniversal True, True

Exit Function
sjdsjdks:
MsgBox Err.Description

End Function

Function PerfilComissao_ListaPerfilModulosVendedor(nCodigoVendedor As Integer) As String
On Error GoTo dkjskdjsk

Dim cStringSQL As String

cStringSQL = "select V_CPM.CodPerfilComissaoModulo, PC.CodPerfilComissao, PC.NomePerfilComissao, V_MV.CodModulo, V_MV.NomeModulo " & _
             "from vendedor_ComissaoPerfilModulo V_CPM " & _
             "Inner Join PerfilComissao PC " & _
             "On PC.CodPerfilComissao=V_CPM.CodPerfilComissao " & _
             "Inner Join Vendedor_ModuloVenda V_MV " & _
             "On V_MV.CodModulo=V_CPM.CodModulo " & _
             "where V_CPM.CodVendedor=" & nCodigoVendedor
 
PerfilComissao_ListaPerfilModulosVendedor = cStringSQL

Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_ListaPercentuaisGrupoProd_Vendedor", vbInformation

End Function


Function PerfilComissao_VerificaPerfilModulosVendedor(nCodigoVendedor As Integer, nCodigoPerfil As Integer, nCodModulo As Integer) As Boolean
On Error GoTo dkjskdjsk

 daoDinnamus.AbrirConexaoUniversal True
 
 If daoDinnamus.GerarResultSet(PerfilComissao_VerificaPerfilModulosVendedor_SQL(nCodigoVendedor, nCodigoPerfil, nCodModulo)).RecordCount > 0 Then _
    PerfilComissao_VerificaPerfilModulosVendedor = True
     
 daoDinnamus.FechaConexaoUniversal , True
 
Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_VerificaPerfilModulosVendedor", vbInformation

End Function
Private Function PerfilComissao_VerificaPerfilModulosVendedor_SQL(nCodigoVendedor As Integer, nCodigoPerfil As Integer, nCodModulo As Integer) As String
On Error GoTo dkjskdjsk

Dim cStringSQL As String

cStringSQL = "select 1 " & _
             "from vendedor_ComissaoPerfilModulo V_CPM " & _
             "Inner Join PerfilComissao PC " & _
             "On PC.CodPerfilComissao=V_CPM.CodPerfilComissao " & _
             "Inner Join Vendedor_ModuloVenda V_MV " & _
             "On V_MV.CodModulo=V_CPM.CodModulo " & _
             "where V_CPM.CodVendedor=" & nCodigoVendedor & " and V_MV.CodModulo=" & nCodModulo & " and PC.CodPerfilComissao=" & nCodigoPerfil
 
PerfilComissao_VerificaPerfilModulosVendedor_SQL = cStringSQL

Exit Function
dkjskdjsk:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_VerificaPerfilModulosVendedor_SQL", vbInformation

End Function


Function PerfilComissao_AlterarPercentual_GrupoServico_PerfilComissaoVendedor(nCodPerfilComissaoModulo As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As Boolean
On Error GoTo kdjskj
Dim bRetornoAcao As Boolean
daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_AlterarPercentual_GrupoServico_PerfilComissaoVendedor_ACAO(nCodPerfilComissaoModulo, nCodigoGrupo, nPercentual)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao_AlterarPercentual_GrupoServico_PerfilComissaoVendedor = bRetornoAcao

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Private Function PerfilComissao_AlterarPercentual_GrupoServico_PerfilComissaoVendedor_ACAO(nCodPerfilComissaoModulo As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As Boolean
On Error GoTo kdjskj

If Not daoDinnamus.ExecutaSQL(PerfilComissao_AlterarComissaoServico_PerfilComissaoVendedor_SQL(nCodPerfilComissaoModulo, nCodigoGrupo, nPercentual)) Then Exit Function

PerfilComissao_AlterarPercentual_GrupoServico_PerfilComissaoVendedor_ACAO = True

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Private Function PerfilComissao_AlterarComissaoServico_PerfilComissaoVendedor_SQL(nCodPerfilComissaoModulo As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "update vendedor_Grupo_Servico set Percentual=" & Replace(nPercentual, ",", ".") & " where CodPerfilComissaoModulo=" & nCodPerfilComissaoModulo & " and CodigoGrupo=" & nCodigoGrupo
 

PerfilComissao_AlterarComissaoServico_PerfilComissaoVendedor_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_AlterarComissaoServico_PerfilComissaoVendedor_SQL", vbInformation
End Function

'---------------
Function PerfilComissao_AlterarPercentual_GrupoProduto_PerfilComissaoVendedor(nCodPerfilComissaoModulo As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As Boolean
On Error GoTo kdjskj
Dim bRetornoAcao As Boolean
daoDinnamus.AbrirConexaoUniversal

bRetornoAcao = PerfilComissao_AlterarPercentual_GrupoProduto_PerfilComissaoVendedor_ACAO(nCodPerfilComissaoModulo, nCodigoGrupo, nPercentual)

daoDinnamus.FechaConexaoUniversal bRetornoAcao

PerfilComissao_AlterarPercentual_GrupoProduto_PerfilComissaoVendedor = bRetornoAcao

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Private Function PerfilComissao_AlterarPercentual_GrupoProduto_PerfilComissaoVendedor_ACAO(nCodPerfilComissaoModulo As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As Boolean
On Error GoTo kdjskj

If Not daoDinnamus.ExecutaSQL(PerfilComissao_AlterarComissaoProduto_PerfilComissaoVendedor_SQL(nCodPerfilComissaoModulo, nCodigoGrupo, nPercentual)) Then Exit Function

PerfilComissao_AlterarPercentual_GrupoProduto_PerfilComissaoVendedor_ACAO = True

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Private Function PerfilComissao_AlterarComissaoProduto_PerfilComissaoVendedor_SQL(nCodPerfilComissaoModulo As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As String
On Error GoTo skdjskdj

Dim cStringSQL As String

cStringSQL = "update vendedor_Grupo_Produto set Percentual=" & Replace(nPercentual, ",", ".") & " where CodPerfilComissaoModulo=" & nCodPerfilComissaoModulo & " and CodigoGrupo=" & nCodigoGrupo
 

PerfilComissao_AlterarComissaoProduto_PerfilComissaoVendedor_SQL = cStringSQL

Exit Function
skdjskdj:
  MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "PerfilComissao_AlterarComissaoProduto_PerfilComissaoVendedor_SQL", vbInformation
End Function


Function PerfilComissao_AtualizarPercentuaisVendedor_Produto(nCodigoPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As Boolean
On Error GoTo jdhsjdhsj

Dim bRetorno As Boolean

daoDinnamus.AbrirConexaoUniversal

bRetorno = PerfilComissao_AtualizarPercentuaisVendedor_Produto_ACAO(nCodigoPerfilComissao, nNovoPercentual, nCodigoGrupo)

daoDinnamus.FechaConexaoUniversal bRetorno

PerfilComissao_AtualizarPercentuaisVendedor_Produto = bRetorno


Exit Function
jdhsjdhsj:
MsgBox Err.Description

End Function
Private Function PerfilComissao_AtualizarPercentuaisVendedor_Produto_ACAO(nCodPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As Boolean
On Error GoTo jdhsjdhsj

If Not daoDinnamus.ExecutaSQL(PerfilComissao_AtualizarPercentuaisVendedor_Produto_SQL(nCodPerfilComissao, nNovoPercentual, nCodigoGrupo)) Then Exit Function

PerfilComissao_AtualizarPercentuaisVendedor_Produto_ACAO = True

Exit Function
jdhsjdhsj:
MsgBox Err.Description

End Function

Private Function PerfilComissao_AtualizarPercentuaisVendedor_Produto_SQL(nCodPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As String
On Error GoTo dkjkdjsk

Dim cStringSQL As String

cStringSQL = "Update Vendedor_Grupo_Produto " & _
             "       Set Vendedor_Grupo_Produto.Percentual = " & Replace(CStr(nNovoPercentual), ",", ".") & _
             "       where Vendedor_Grupo_Produto.Id in              " & _
             "       (                                               " & _
             "          select ID From Vendedor_Grupo_Produto  VGP   " & _
             "            where VGP.CodPerfilComissaoModulo in       " & _
             "             (select VCPM.CodPerfilComissaoModulo      " & _
             "                from Vendedor_ComissaoPerfilModulo VCPM" & _
             "                  Where VCPM.CodPerfilComissao =  " & nCodPerfilComissao & _
             "              )                                        " & _
             "              and VGP.CodigoGrupo=" & nCodigoGrupo & _
             "        )                                              "


PerfilComissao_AtualizarPercentuaisVendedor_Produto_SQL = cStringSQL

Exit Function
dkjkdjsk:
MsgBox Err.Description

End Function
'-----------'
Function PerfilComissao_AtualizarPercentuaisVendedor_Servico(nCodigoPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As Boolean
On Error GoTo jdhsjdhsj

Dim bRetorno As Boolean

daoDinnamus.AbrirConexaoUniversal

bRetorno = PerfilComissao_AtualizarPercentuaisVendedor_Servico_ACAO(nCodigoPerfilComissao, nNovoPercentual, nCodigoGrupo)

daoDinnamus.FechaConexaoUniversal bRetorno

PerfilComissao_AtualizarPercentuaisVendedor_Servico = bRetorno


Exit Function
jdhsjdhsj:
MsgBox Err.Description

End Function
Private Function PerfilComissao_AtualizarPercentuaisVendedor_Servico_ACAO(nCodPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As Boolean
On Error GoTo jdhsjdhsj

If Not daoDinnamus.ExecutaSQL(PerfilComissao_AtualizarPercentuaisVendedor_Servico_SQL(nCodPerfilComissao, nNovoPercentual, nCodigoGrupo)) Then Exit Function

PerfilComissao_AtualizarPercentuaisVendedor_Servico_ACAO = True

Exit Function
jdhsjdhsj:
MsgBox Err.Description

End Function

Private Function PerfilComissao_AtualizarPercentuaisVendedor_Servico_SQL(nCodPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As String
On Error GoTo dkjkdjsk

Dim cStringSQL As String

cStringSQL = "Update Vendedor_Grupo_Servico " & _
             "       Set Vendedor_Grupo_Servico.Percentual = " & Replace(CStr(nNovoPercentual), ",", ".") & _
             "       where Vendedor_Grupo_Servico.Id in              " & _
             "       (                                               " & _
             "          select ID From Vendedor_Grupo_Servico  VGS   " & _
             "            where VGS.CodPerfilComissaoModulo in       " & _
             "             (select VCPM.CodPerfilComissaoModulo      " & _
             "                from Vendedor_ComissaoPerfilModulo VCPM" & _
             "                  Where VCPM.CodPerfilComissao =  " & nCodPerfilComissao & _
             "              )                                        " & _
             "              and VGS.CodigoGrupo=" & nCodigoGrupo & _
             "        )                                              "


PerfilComissao_AtualizarPercentuaisVendedor_Servico_SQL = cStringSQL

Exit Function
dkjkdjsk:
MsgBox Err.Description

End Function



Private Function PerfilComissao_SincronizaGrupoPerfilModulo_Vendedor_Grupo_SQL(nCodPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As String
On Error GoTo dkjkdjsk

Dim cStringSQL As String

cStringSQL = "INSERT INTO Vendedor_Grupo_Produto" & _
                      "(CodPerfilComissaoModulo, CodigoGrupo, Percentual, Loja) " & _
"(  SELECT distinct V_CPM.CodPerfilComissaoModulo," & nCodigoGrupo & "," & Replace(nNovoPercentual, ",", ".") & ",v.Loja " & _
"    FROM  vendedor V " & _
"        INNER JOIN Vendedor_ComissaoPerfilModulo  V_CPM " & _
"            ON V.CHAVEUNICA = V_CPM.CodVendedor " & _
"        INNER JOIN Vendedor_Grupo_Produto V_G_P " & _
"            on V_G_P.CodPerfilComissaoModulo=V_CPM.CodPerfilComissaoModulo " & _
"    WHERE   V_CPM.CodPerfilComissao=" & nCodPerfilComissao & " and " & _
"        not V_G_P.CodPerfilComissaoModulo in " & _
"             ( SELECT V_CPM.CodPerfilComissaoModulo " & _
"                FROM  vendedor V " & _
"                    INNER JOIN Vendedor_ComissaoPerfilModulo  V_CPM " & _
"                        ON V.CHAVEUNICA = V_CPM.CodVendedor " & _
"                    INNER JOIN Vendedor_Grupo_Produto V_G_P " & _
"                        on V_G_P.CodPerfilComissaoModulo=V_CPM.CodPerfilComissaoModulo " & _
"                WHERE   V_CPM.CodPerfilComissao=" & nCodPerfilComissao & " and " & _
"                    V_G_P.CodigoGrupo=" & nCodigoGrupo & " " & _
"            ) " & _
")"



PerfilComissao_SincronizaGrupoPerfilModulo_Vendedor_Grupo_SQL = cStringSQL

Exit Function
dkjkdjsk:
MsgBox Err.Description

End Function


Private Function PerfilComissao_SincronizaGrupoPerfilModulo_Vendedor_Servico_SQL(nCodPerfilComissao As Integer, nNovoPercentual As Currency, nCodigoGrupo As Integer) As String
On Error GoTo dkjkdjsk

Dim cStringSQL As String

cStringSQL = "INSERT INTO Vendedor_Grupo_Servico" & _
                      "(CodPerfilComissaoModulo, CodigoGrupo, Percentual, Loja) " & _
"(  SELECT distinct V_CPM.CodPerfilComissaoModulo," & nCodigoGrupo & "," & Replace(nNovoPercentual, ",", ".") & ",v.Loja " & _
"    FROM  vendedor V " & _
"        INNER JOIN Vendedor_ComissaoPerfilModulo  V_CPM " & _
"            ON V.CHAVEUNICA = V_CPM.CodVendedor " & _
"        INNER JOIN Vendedor_Grupo_Servico V_G_P " & _
"            on V_G_P.CodPerfilComissaoModulo=V_CPM.CodPerfilComissaoModulo " & _
"    WHERE   V_CPM.CodPerfilComissao=" & nCodPerfilComissao & " and " & _
"        not V_G_P.CodPerfilComissaoModulo in " & _
"             ( SELECT V_CPM.CodPerfilComissaoModulo " & _
"                FROM  vendedor V " & _
"                    INNER JOIN Vendedor_ComissaoPerfilModulo  V_CPM " & _
"                        ON V.CHAVEUNICA = V_CPM.CodVendedor " & _
"                    INNER JOIN Vendedor_Grupo_Servico V_G_P " & _
"                        on V_G_P.CodPerfilComissaoModulo=V_CPM.CodPerfilComissaoModulo " & _
"                WHERE   V_CPM.CodPerfilComissao=" & nCodPerfilComissao & " and " & _
"                    V_G_P.CodigoGrupo=" & nCodigoGrupo & " " & _
"            ) " & _
")"



PerfilComissao_SincronizaGrupoPerfilModulo_Vendedor_Servico_SQL = cStringSQL

Exit Function
dkjkdjsk:
MsgBox Err.Description

End Function



