--SELECT * FROM NFE_SCHEMAS_XML_QUERY

select distinct nfe.codigonfeproduto,nfe.codigonfe, nfe.codigoproduto,
	nfe.basecalcicms vBCUFDest ,
	aliq_uf.percentual pICMSUFDest ,	
	nfe.aliqoutaicms pICMSInter ,	 
	case year(getdate())
		when 2016 then 40
		when 2017 then 60
		when 2018 then 80
		else 100 
	end pICMSInterPart,
	round(cast(isnull(nfe.valoricms,0) - round(isnull(nfe.basecalcicms,0) *  isnull(aliq_uf.percentual/100,0),2) as float) * (case year(getdate())
			when 2016 then cast(0.40 as float)
			when 2017 then cast(0.60 as float)
			when 2018 then cast(0.80 as float)
			else 100
		end 
	),2) vICMSUFDest,
	round(cast(isnull(nfe.valoricms,0) - round(isnull(nfe.basecalcicms,0) *  isnull(aliq_uf.percentual/100,0),2) as float) * (case year(getdate())
			when 2016 then cast(0.60 as float)
			when 2017 then cast(0.40 as float)
			when 2018 then cast(0.20 as float)
			else 0 
		end 
	),2) vICMSUFRemet ,
	round(cast(nfe.basecalcicms as float)  * cast(0.02 as float),2) vFCPUFDest ,
	2 pFCPUFDest 
	from nfe_prod nfe
		inner join nfe_dest dest
			on dest.codigonfe=nfe.codigonfe  
		inner join itensgradeproduto ig
			on ig.chaveunica=nfe.codigoproduto
		inner join cadproduto cp
			on cp.chaveunica=ig.codigo
		inner join aliquotas aliq
			on nfe.aliqoutaicms=aliq.icms
		inner join aliquotas_uf aliq_uf
			on aliq_uf.codigoaliquota=aliq.codigo and dest.uf=aliq_uf.uf
		inner join nfe_emit emit
			on emit.codigonfe = dest.codigonfe and emit.codigonfe =nfe.codigonfe
		
	where    dest.tipodocid='CPF' and isnull(dest.uf,'') <> isnull(emit.uf,'') and CodigoNFEProduto=:CodigoNFEProduto

/*

select 

select * from nfe_dest

select * from aliquotas
select * from aliquotas_uf*/
update nfe_dest set tipodocid='CPF'