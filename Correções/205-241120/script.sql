-- SCRIPT DO PACOTE 1.1-DTI-165-130815

DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'


if(select count(*) from INFORMATION_SCHEMA.ROUTINES where ROUTINE_NAME='DetalhesDaVenda')>0
begin
   drop proc DetalhesDaVenda
end

exec('
create procedure DetalhesDaVenda
(@produtos varchar(1000))
as
declare @DataInicial datetime
declare @DataFinal datetime
declare @Loja varchar(10)
declare @Cliente varchar(10)
declare @Vendedor varchar(10)
declare @Forma varchar(10)
declare @prod varchar(100)

select top 1 
	@DataInicial=datai,
	@DataFinal=dataf,
	@Loja = ltrim(rtrim(cast(Codigo as varchar))),
	@Cliente = ltrim(rtrim(partexto1)),
	@Vendedor = ltrim(rtrim(partexto2)),
	@Forma = ltrim(rtrim(partextoG))
from parrelatorios 

select   do.hora, do.NumeroComanda,do.codigo,do.data,do.codcliente,do.cliente,do.vendedor,do.desconto,
	io.codprod,io.descricao,io.quantidade,io.preco,io.descv,io.total,0 idforma,'''' conta,io.idunico, io.codtam,io.nomecor,''ITENSORC'' TABELA, io.liquido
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
	and  @produtos    like  (case when len(ltrim(rtrim(@produtos)))>0 then  ''%<'' + (cast(io.codprod as varchar)) +''>%'' else @produtos end)

UNION
select  '''' hora,do.NumeroComanda,do.codigo,'''','''','''',do.vendedor,0,
	0,po.grupoforma,0,0,0,po.valor,po.idunico idforma,po.forma +'' - ''+ p.descricao conta,po.idunico,'''','''',''PAGTOORC'' TABELA,0 liquido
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
	and do.codigo 
in (select distinct do.codigo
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
	and  @produtos    like  (case when len(ltrim(rtrim(@produtos)))>0 then  ''%<'' + (cast(io.codprod as varchar)) +''>%'' else @produtos end)
)


union 
select  '''' hora,do.NumeroComanda,do.codigo,do.data,do.codcliente,do.cliente,do.vendedor,do.desconto,
	idev.codprod,idev.descricao,idev.quantidade,idev.preco,idev.descv,idev.total,0 idforma,'''' conta,idev.idunico,'''','''', ''AITENSDEVOLVIDOS'' TABELA, idev.liquido liquido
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
	and  @produtos    like  (case when len(ltrim(rtrim(@produtos)))>0 then  ''%<'' + (cast(idev.codprod as varchar)) +''>%'' else @produtos end)
')

