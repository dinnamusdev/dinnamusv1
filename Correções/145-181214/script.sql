-- script parte update 145-181214

--use principal

declare @comando varchar(100)

-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
if(select count(*) from sysobjects where name='DetalhesDaVenda' and xtype ='P')=0
begin
   set @comando = 'CREATE   procedure DetalhesDaVenda'
end
else
begin
   set @comando = 'alter   procedure DetalhesDaVenda'
end

exec( @comando + 
'

as
declare @DataInicial datetime
declare @DataFinal datetime
declare @Loja varchar(10)
declare @Cliente varchar(10)
declare @Vendedor varchar(10)
declare @Forma varchar(10)

select top 1 
	@DataInicial=datai,
	@DataFinal=dataf,
	@Loja = ltrim(rtrim(cast(Codigo as varchar))),
	@Cliente = ltrim(rtrim(partexto1)),
	@Vendedor = ltrim(rtrim(partexto2)),
	@Forma = ltrim(rtrim(partextoG))
from parrelatorios 

select  do.NumeroComanda,do.codigo,do.data,do.codcliente,do.cliente,do.vendedor,do.desconto,
	io.codprod,io.descricao,io.quantidade,io.preco,io.descv,io.total,0 idforma,'''' conta,io.idunico, io.codtam,io.nomecor,''ITENSORC'' TABELA
	from dadosorc do
		inner join itensorc io
			on io.codigo=do.codigo
		inner join pagtoorc po
			on po.codigo=do.codigo
	where do.recebido=''S'' and do.data>=@DataInicial and do.data<=@DataFinal 
	and do.loja=(case when @Loja=''0'' then do.loja else @Loja end )
	and do.codcliente =(case when @Cliente=''0'' then do.codcliente else @Cliente end )
	and do.codvendedor =(case when @Vendedor=''0'' then do.codvendedor else @Vendedor end )
	and po.codforma =(case when @Forma=''0'' then po.codforma else @Forma end )

UNION
select do.NumeroComanda,do.codigo,'''','''','''',do.vendedor,0,
	0,po.grupoforma,0,0,0,po.valor,po.idunico idforma,po.forma +'' - ''+ p.descricao conta,po.idunico,'''','''',''PAGTOORC'' TABELA
	from dadosorc do
		inner join pagtoorc po
			on po.codigo=do.codigo
		inner join planodecontas p 
			on p.conta=po.forma  
	where do.recebido=''S'' and do.data>=@DataInicial and do.data<=@DataFinal 
	and do.loja=(case when @Loja=''0'' then do.loja else @Loja end )
	and do.codcliente =(case when @Cliente=''0'' then do.codcliente else @Cliente end )
	and do.codvendedor =(case when @Vendedor=''0'' then do.codvendedor else @Vendedor end )
	and po.codforma =(case when @Forma=''0'' then po.codforma else @Forma end )

union 
select  do.NumeroComanda,do.codigo,do.data,do.codcliente,do.cliente,do.vendedor,do.desconto,
	idev.codprod,idev.descricao,idev.quantidade,idev.preco,idev.descv,idev.total,0 idforma,'''' conta,idev.idunico,'''','''', ''AITENSDEVOLVIDOS'' TABELA
	from dadosorc do
		inner join itensdevolvidos idev
			on idev.codigo=do.codigo
		inner join pagtoorc po
			on po.codigo=do.codigo
	where do.recebido=''S'' and do.data>=@DataInicial and do.data<=@DataFinal
	and do.loja=(case when @Loja=''0'' then do.loja else @Loja end )
	and do.codcliente =(case when @Cliente=''0'' then do.codcliente else @Cliente end )
	and do.codvendedor =(case when @Vendedor=''0'' then do.codvendedor else @Vendedor end )
	and po.codforma =(case when @Forma=''0'' then po.codforma else @Forma end )
')

--DELETE FROM BLV_DTI WHERE  idScriptAtualizacao='1.1-DTI-144-281114'