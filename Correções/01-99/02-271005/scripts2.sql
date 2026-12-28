------------------------------/
--- ATUALIZACAO DA TABELA DADOSPED
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'DADOSPED') AND (syscolumns.name = 'valorIPI')
) =0
ALTER TABLE DADOSPED ADD valorIPI MONEY NULL
go  