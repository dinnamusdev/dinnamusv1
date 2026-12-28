\S

--*****************************


--ALTERA A TABELA CAIXAS
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'CAIXAS_TMP') 
) >0
DROP TABLE CAIXAS_TMP

SELECT * INTO CAIXAS_TMP FROM CAIXAS

DELETE FROM CAIXAS 

-- REMOVE O CAMPO CAIXAS.ID
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'CAIXAS') AND (syscolumns.name = 'ID')
) >0
 ALTER TABLE CAIXAS DROP COLUMN ID 	
 GO


ALTER TABLE CAIXAS DROP COLUMN CODIGO
GO
	
--RECRIA O CAMPO CAIXAS.CODIGO COMO AUTO-INCREMT.
 ALTER TABLE CAIXAS ADD CODIGO
  [int] IDENTITY (1, 1) NOT FOR REPLICATION  NOT NULL 
GO

SET IDENTITY_INSERT  CAIXAS ON
GO
INSERT INTO CAIXAS(   loja, nome, sigladousuario, confirma, IMPRESSORAFISCAL, porta, Status, OperadorCX, ControleCx, AbilitarTEF, ImpressoraNaoFiscal, gaveta, Filial, CODIGO)
	   SELECT    loja, nome, sigladousuario, confirma, IMPRESSORAFISCAL, porta, Status, OperadorCX, ControleCx, AbilitarTEF, ImpressoraNaoFiscal, gaveta, Filial,  CODIGO FROM CAIXAS_TMP
GO
SET IDENTITY_INSERT CAIXAS OFF
GO


