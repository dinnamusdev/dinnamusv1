--FERNANDO ZOE
--11/10/2005
--CAMPOS NOVOS DA TRANSFERENCIA E RECEBIMENTO DE ESTOQUE
use principal 

-- ALTERACAO DA TABELA DADOSTRANSF
---------------------------------------------------------------------------------------
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadostransf') AND (syscolumns.name = 'datarecebimento')
) =0
ALTER TABLE dadostransf ADD datarecebimento datetime NULL
go  

---------------------------------------------------------------------------------------
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadostransf') AND (syscolumns.name = 'horarecebimento')
) =0
ALTER TABLE dadostransf ADD horarecebimento varchar(10) NULL
go 
---------------------------------------------------------------------------------------
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadostransf') AND (syscolumns.name = 'dataconfirmacao')
) =0
ALTER TABLE dadostransf ADD dataconfirmacao datetime NULL
go
---------------------------------------------------------------------------------------

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadostransf') AND (syscolumns.name = 'horaconfirmacao')
) =0
ALTER TABLE dadostransf ADD horaconfirmacao varchar(10) NULL
go

---------------------------------------------------------------------------------------
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadostransf') AND (syscolumns.name = 'usuariorecebedor')
) =0 
ALTER TABLE dadostransf ADD usuariorecebedor varchar(50) NULL
go
---------------------------------------------------------------------------------------

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadostransf') AND (syscolumns.name = 'datacancelamento')
) =0 
ALTER TABLE dadostransf ADD datacancelamento datetime NULL
go
---------------------------------------------------------------------------------------

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadostransf') AND (syscolumns.name = 'situacao')
) =0 
ALTER TABLE dadostransf ADD situacao int NULL
go
---------------------------------------------------------------------------------------
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensmovtrans') AND (syscolumns.name = 'itensconfirmados')
) =0 
ALTER TABLE itensmovtrans ADD itensconfirmados int NULL
go
---------------------------------------------------------------------------------------
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadosrecebidos') AND (syscolumns.name = 'lojaorigem')
) =0 
-- ALTERACAO DA TABELA DADOSRECEBIDOS
ALTER TABLE dadosrecebidos ADD lojaorigem int NULL
go
---------------------------------------------------------------------------------------
-- TABELA AUXILIAR PARA RECEBIMENTO DE ITENS

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensmovrec_aux') 
) =0 

CREATE TABLE [itensmovrec_aux] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[codigotransf] [int] NULL ,
	[confirmado] [int] NULL ,
	[chaveunicaprod] [bigint] NULL ,
	[descricao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[tamanho] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[cor] [varchar] (30) COLLATE Latin1_General_CI_AS NULL ,
	[QtTransferida] [int] NULL ,
	[QtRecebida] [int] NULL ,
	[codigo] [bigint] NULL ,
	CONSTRAINT [PK_itensmovrec_aux] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO

----------------------------------------------------------------------------------
--TABELA DADOSMOVIESTOQUE
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'DadosMoviEstoque') AND (syscolumns.name = 'codigotmp')
) =0 
ALTER TABLE DadosMoviEstoque ADD codigotmp int NULL
go
------------------------------------------------------------------------------------
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'DadosMoviEstoque') AND (syscolumns.name = 'codigotransferencia')
) =0 
ALTER TABLE DadosMoviEstoque ADD codigotransferencia int NULL
go
----------------------------------------------------------------------------------
--  TABELA DE LOJA : CAMPOS QUE PERMITE/BLOQUEIA O ENVIO DE MERCADORIA COM ESTOQUE ZERADO OU NEGATIVO
IF ( SELECT     COUNT(*)  FROM sysobjects INNER JOIN syscolumns ON sysobjects.id = syscolumns.id WHERE (sysobjects.name = 'LOJAS') AND (syscolumns.name = 'BloqueiaProdutoZeradoTransferencia') ) =0 
	begin
		ALTER TABLE LOJAS ADD BloqueiaProdutoZeradoTransferencia bit NULL	
		UPDATE LOJAS SET BloqueiaProdutoZeradoTransferencia=0 	
	end
go