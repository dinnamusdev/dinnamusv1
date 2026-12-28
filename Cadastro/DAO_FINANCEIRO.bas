Attribute VB_Name = "DAO_FINANCEIRO"
Private dDao As New DAO_DinnamuS.conexao
Public Function Financeiro_DefinirDao(ddaoDinnamus As DAO_DinnamuS.conexao)
On Error GoTo skdjskdjk

Set dDao = ddaoDinnamus

Exit Function
skdjskdjk:
MsgBox Err.Description
End Function
Public Function Financeiro_ExcluirCentroCusto(nCodigoPadraoContabil As Integer, cNomeTabela As String) As Boolean
On Error GoTo skdjs

Financeiro_ExcluirCentroCusto = dDao.ExecutaSQL("delete from " & cNomeTabela & " where codigo=" & nCodigoPadraoContabil)

Exit Function
skdjs:
MsgBox Err.Description
End Function

Public Function Financeiro_ExcluirCentroCusto_Detalhes(nIdCodigoPadraoContabilItem As Integer) As Boolean
On Error GoTo skdjs

Financeiro_ExcluirCentroCusto_Detalhes = dDao.ExecutaSQL("delete from Financeiro_PadraoContabil_Itens where id=" & nIdCodigoPadraoContabilItem)

Exit Function
skdjs:
MsgBox Err.Description
End Function


Public Function Financeiro_IncluirCentroCusto(pPadrao As PadraoContabil, cNomeTabela As String) As Boolean
On Error GoTo skjskjd


 Financeiro_IncluirCentroCusto = dDao.ExecutaSQL("insert into " & cNomeTabela & "(Nome) values ('" & pPadrao.Nome & "')")
    
 


Exit Function
skjskjd:
MsgBox Err.Description
End Function
Public Function Financeiro_UpdateCentroCusto(pPadrao As PadraoContabil, cNomeTabela As String) As Boolean
On Error GoTo skjskjd


Financeiro_UpdateCentroCusto = dDao.ExecutaSQL("update " & cNomeTabela & " set Nome='" & pPadrao.Nome & "' where codigo=" & pPadrao.Codigo)
    

Exit Function
skjskjd:
MsgBox Err.Description
End Function

Public Function Financeiro_IncluirPadraoContabilItens(pPadraoContabilItens As PadraoContabil_Itens) As Boolean
On Error GoTo kdjaskdj


Financeiro_IncluirPadraoContabilItens = dDao.ExecutaSQL( _
"INSERT INTO Financeiro_PadraoContabil_Itens([CodigoPadraoContabil], [Conta], [Tipo], [IdentificadorCampo]) " & _
"VALUES( " & pPadraoContabilItens.CodigoPadraoContabil & "," & pPadraoContabilItens.Conta & ", '" & pPadraoContabilItens.Tipo & "', " & pPadraoContabilItens.IdentificadorCampo & ")")



Financeiro_IncluirPadraoContabilItens = True

Exit Function
kdjaskdj:
MsgBox Err.Description
End Function

Public Function Financeiro_UpdatePadraoContabilItens(pPadraoContabilItens As PadraoContabil_Itens) As Boolean
On Error GoTo kdjaskdj


Financeiro_UpdatePadraoContabilItens = dDao.ExecutaSQL( _
"UPDATE Financeiro_PadraoContabil_Itens " & _
"SET   Conta=" & pPadraoContabilItens.Conta & _
", Tipo='" & pPadraoContabilItens.Tipo & "' , IdentificadorCampo= " & pPadraoContabilItens.IdentificadorCampo & _
" WHERE id=" & pPadraoContabilItens.id)


Financeiro_UpdatePadraoContabilItens = True

Exit Function
kdjaskdj:
MsgBox Err.Description
End Function


