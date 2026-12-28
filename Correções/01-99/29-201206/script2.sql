if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[ComissaoVendedores]') and OBJECTPROPERTY(id, N'IsProcedure') = 1)
drop procedure [dbo].[ComissaoVendedores]
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS OFF 
GO

CREATE PROCEDURE dbo.ComissaoVendedores 
(@dDataInicial datetime,
 @dDataFinal datetime,
 @cCodVendedor varchar(5),
 @nFilial int,
 @nTipoRelatorioVendaOrc int /*  1 - Definitiva 2-Condicional 3-Todas  */
)

 AS

SELECT     'OS-ITENS' TIPO ,ia.codigo, ated.codatendente CodVendedor,v.nome Vendedor,
	   ia.idunico CodItem,cp.nome NomeItem,gp.descricao Grupo, ia.quantidade,ia.preco, ia.total, ia.ComissaoVendedor, ia.DataComissao ,
	   ia.liquido,ated.filial, '' VendaCondicional, ated.dataEntrada data , cp.codigo CodigoIdIem , ated.nomecliente   Cliente    , v.comissao              		
	FROM ItensAcrescentados ia 
		INNER JOIN atendimento ated 
			ON ia.codigo = ated.codigo
		inner join itensgradeproduto ig
			on ig.chaveunica=ia.coditem
		inner join cadproduto cp
			on cp.chaveunica = ig.codigo
		left outer join grupo gp
			on gp.codigo=cp.grupo
		inner join Vendedor v
			on v.codigo=ated.codatendente
	where not ia.ComissaoVendedor is null and  
		   ia.Datacomissao >=@dDataInicial  and ia.Datacomissao <=@dDataFinal and
		   ated.codatendente = (case when @cCodVendedor='0' then ated.codatendente else @cCodVendedor end ) and
		   ated.filial = (case when @nFilial = 0 then ated.filial else @nFilial end)
		 


UNION

SELECT   'OS-SERV',  sr.codigo, ated.codatendente,v.nome,
	   sr.idunico CodItem , ts.nome, gs.nome,sr.qt,sr.preco, sr.total, sr.ComissaoVendedor, sr.DataComissao, sr.liquido, ated.filial,'' VendaCondicional, ated.dataEntrada data ,
	    ts.codigo  CodigoIdIem , ated.nomecliente   Cliente, v.comissao             		                       
	FROM ServicosRealizados sr 
		INNER JOIN atendimento ated 
			ON sr.codigo = ated.codigo
		INNER JOIN TABELADESERVICOS TS	
			ON TS.CODIGO=sr.coditem
		inner join Vendedor v
			on v.codigo=ated.codatendente
		left outer join GrupoServico GS
			on gs.Codigo=ts.codgrupo

	where not sr.ComissaoVendedor is null and 
		   sr.Datacomissao >=@dDataInicial  and sr.Datacomissao <=@dDataFinal and
		   ated.codatendente = (case when @cCodVendedor='0' then ated.codatendente else @cCodVendedor end ) and
		   ated.filial = (case when @nFilial = 0 then ated.filial else @nFilial end)

union



SELECT 'ORC-DEF',IO.codigo, DO.CODVENDEDOR,v.nome,
	   IO.idunico CodItem,CP.nome, gp.descricao,IO.quantidade,io.preco, io.total, io.ComissaoVendedor, io.DataComissao,io.liquido, do.filial ,do.VendaCondicional, do.data,
	cp.codigo CodigoIdIem ,do.Cliente, v.comissao
	FROM DADOSORC DO
		INNER JOIN ITENSORC IO
			ON IO.CODIGO=DO.CODIGO
		inner join itensgradeproduto ig
			on ig.chaveunica=IO.CODPROD
		inner join cadproduto cp
			on cp.chaveunica = ig.codigo
		left outer join grupo gp
			on gp.codigo=cp.grupo
		inner join Vendedor v
			on v.codigo=do.codvendedor
	where recebido='S'  and 
	           do.codvendedor = (case when @cCodVendedor='0' then do.codvendedor else @cCodVendedor end ) and
	           do.filial = (case when @nFilial = 0 then do.filial else @nFilial end)  and
                       io.Datacomissao >=@dDataInicial  and io.Datacomissao <=@dDataFinal and 
      	         do.codigo = (case when @nTipoRelatorioVendaOrc in (1,3) then do.codigo else -1 end)
union
		
SELECT 'ORC-COND',IO.codigo, DO.CODVENDEDOR,v.nome,
	   IO.idunico CodItem,CP.nome, gp.descricao,IO.quantidade,io.preco, io.total, io.ComissaoVendedor, io.DataComissao,io.liquido, do.filial ,do.VendaCondicional, do.data ,
   	cp.codigo CodigoIdIem  ,do.Cliente    , v.comissao                                       
	FROM DADOSORC DO
		INNER JOIN ITENSORC IO
			ON IO.CODIGO=DO.CODIGO
		inner join itensgradeproduto ig
			on ig.chaveunica=IO.CODPROD
		inner join cadproduto cp
			on cp.chaveunica = ig.codigo
		left outer join grupo gp
			on gp.codigo=cp.grupo
		inner join Vendedor v
			on v.codigo=do.codvendedor
	where recebido='S'  and 
	           do.codvendedor = (case when @cCodVendedor='0' then do.codvendedor else @cCodVendedor end ) and
	           do.filial = (case when @nFilial = 0 then do.filial else @nFilial end)  and
                       do.Data >=@dDataInicial  and do.Data <=@dDataFinal and 
                       do.Vendacondicional=1 and			
      	         do.codigo = (case when @nTipoRelatorioVendaOrc in (2,3) then do.codigo else -1 end)
GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

