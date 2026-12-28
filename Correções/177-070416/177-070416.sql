-- script parte da update 177-070416
--declare @comando varchar(50)

--

if(select count(*) from INFORMATION_SCHEMA.ROUTINES 
	where lower(specific_name)=  'sp_Crediario_Listar')=1 
begin

	EXEC('drop procedure sp_Crediario_Listar')
end

exec('CREATE  Procedure sp_Crediario_Listar

@nLojaAtual int,
@nCodigoCliente bigint,
@StatusVencimento varchar(20),
@Situacao varchar(30),
@VencimentoInicial smalldatetime,
@VencimentoFinal smalldatetime,
@EmissaoInicial smalldatetime,
@EmissaoFinal smalldatetime,
@PagtoInicial smalldatetime,
@PagtoFinal smalldatetime,

as
--declare @datainicial smalldatetime
declare @datafinal smalldatetime
if @PagtoInicial is null or @PagtoInicial=''1900-01-01 00:00:00.000'' 
  set @datafinal=DATEADD(year,50,@VencimentoFinal)
else
  set @datafinal=@PagtoFinal

--PRINT CAST(@datafinal AS VARCHAR)
--//SET @listagem = CURSOR
--SCROLL STATIC FOR

 select cl.nome nomecliente,ar.*, CASE WHEN ar.situacao = ''Q'' THEN ''Quitado'' 
	        WHEN ar.situacao = ''A'' THEN ''Amortizado'' 
		WHEN ar.situacao = ''N'' THEN ''Pendente''  
	   END Detalhe , 
 	    datediff(dd,ar.vencimento,getdate())    atraso, 
	   case when datediff(dd,ar.dataresto,getdate()) > 0   
   		     then ''VENCIDA''  
		     else ''A_VENCER''  
	   end status_venc,    	 
	   case when datediff(dd,ar.vencimento,getdate()) >0   
 		then 
		  round( ((lj.juros/100) * ar.valorrestante ) *   datediff(dd,ar.dataresto,getdate())   ,2) + isnull(ar.juros_residual,0)   
		else 
		    0  
		end Valor_juros,  
	   case when datediff(dd,ar.vencimento,getdate()) >0 
 		then 
			ar.valorrestante + round( ((lj.juros/100) * ar.valorrestante) *   datediff(dd,ar.dataresto,getdate())   ,2)  + + isnull(ar.juros_residual,0) 
		else 
		    ar.valorrestante  
		end Valor_com_juros, 

	  (select isnull(sum(valorpago),0) 
		from baixarec br 
		where br.codigo=ar.codigo and 
			isnull(recibo,'''')<>''C'' and 
		br.datapagamento >= @PagtoInicial and  
		         br.datapagamento <= @datafinal ) Valor_Pago,                        

          (select isnull(sum(desconto),0) 
		from baixarec br 
		where 	br.codigo=ar.codigo and 
			isnull(recibo,'''')<>''C''   and		
		br.datapagamento >= @PagtoInicial and  
		         br.datapagamento <= @datafinal 
		) Desconto                        
from areceber ar 
	inner join Lojas Lj 
		on lj.codigo=ar.loja  
	inner join clientes cl
		on cl.codigo=ar.codcliente

where 	
isnull(ar.registro_excluido,0)=0  and 

ar.codcliente= case when @nCodigoCliente =0 then ar.codcliente else @nCodigoCliente end and 

ar.loja= @nLojaAtual and

@StatusVencimento =  
case 
  when isnull(@StatusVencimento,'''')='''' then @StatusVencimento
  when datediff(d,ar.dataresto,getdate())>0 then ''VENCIDA''
  else  ''A VENCER''
end
                   
and @situacao LIKE ''%'' + ar.situacao  +''%'' 
and ar.vencimento >= (case when @VencimentoInicial is null OR @VencimentoInicial=''1900-01-01 00:00:00.000'' then ar.vencimento  else @VencimentoInicial end)
and ar.vencimento <=(case when @VencimentoFinal is null OR @VencimentoFinal=''1900-01-01 00:00:00.000'' then ar.vencimento  else @VencimentoFinal end)
and ar.emissao >= (case when @EmissaoInicial is null OR @EmissaoInicial =''1900-01-01 00:00:00.000'' then ar.emissao  else @EmissaoInicial end)
and ar.emissao <=(case when @EmissaoFinal is null OR @EmissaoFinal=''1900-01-01 00:00:00.000'' then ar.emissao  else @EmissaoFinal end)
and ar.codigo in
(
    case when @PagtoInicial is null or @PagtoInicial=''1900-01-01 00:00:00.000''
	 then ar.codigo
	 else (select distinct baixa.codigo 
			from baixarec baixa 
			where baixa.datapagamento >= @PagtoInicial and  
			      baixa.datapagamento <= @PagtoFinal and baixa.codigo=ar.codigo)
	 end 
	

)
')





