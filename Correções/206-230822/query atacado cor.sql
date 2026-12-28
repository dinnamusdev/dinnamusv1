declare @codigovenda bigint
set @codigovenda= 109909000128

---update itensorc set quantidade=10 where idunico=109904253


select codprod,idunico,descricao,quantidade,preco,total,codcor,codtam,nomecor from itensorc where codigo=@codigovenda

select descricao,codcor,nomecor,codtam, sum(quantidade) 
from itensorc where codigo=@codigovenda group by descricao,codcor,nomecor,codtam


 select cp.codigo , cp.nome,ig.cor, '' tamanho, Sum(io.Quantidade) quantidade_vendida, itp.precovenda preco_vendido,
     sum(io.total) total,cp.qtparatabelasubstituta,cp.tabelasubstituta, 
    itp.precovenda precosubstituto,  
    isnull(itp.precovenda,0) *sum(io.quantidade) totalsubstituto,   
    sum(io.total)- isnull(itp.precovenda,0) *sum(io.quantidade) diferenca  
from   
 itensorc io,
     itensgradeproduto ig, cadproduto cp,  
    itenstabelapreco itp, tabeladepreco tp  
where   
     cp.chaveunica=ig.codigo and  
    io.codprod = ig.chaveunica and  
     io.codigo=  @codigovenda   and tp.chaveunica=itp.codigo and  
    tp.Codigo = cp.tabelasubstituta And io.codprod = itp.CodigoProduto and  
 io.codprod = itp.CodigoProduto and  
 io.tabela  in ( case when isnull(cp.tabelabaseatacado,0) = 0 then  
         '' else (case when isnull(cp.tabelabaseatacado,0)=-1  
        then io.tabela else (select tp3.descricao   
             from tabeladepreco tp3 where tp3.codigo=cp.tabelabaseatacado) end)   
      end )   and isnull(cp.desc_atacado_cor,0)=1
   group by  cp.codigo,cp.nome, ig.cor,
    cp.qtparatabelasubstituta,cp.tabelasubstituta,itp.precovenda ,itp.precovenda
      Having Sum(io.Quantidade) >= cp.qtparatabelasubstituta

union
 select cp.codigo , cp.nome,ig.cor,ig.tamanho, Sum(io.Quantidade) quantidade_vendida, itp.precovenda preco_vendido,
     sum(io.total) total,cp.qtparatabelasubstituta,cp.tabelasubstituta, 
    itp.precovenda precosubstituto,  
    isnull(itp.precovenda,0) *sum(io.quantidade) totalsubstituto,   
    sum(io.total)- isnull(itp.precovenda,0) *sum(io.quantidade) diferenca  
from   
 itensorc io,
     itensgradeproduto ig, cadproduto cp,  
    itenstabelapreco itp, tabeladepreco tp  
where   
     cp.chaveunica=ig.codigo and  
    io.codprod = ig.chaveunica and  
     io.codigo=  @codigovenda   and tp.chaveunica=itp.codigo and  
    tp.Codigo = cp.tabelasubstituta And io.codprod = itp.CodigoProduto and  
 io.codprod = itp.CodigoProduto and  
 io.tabela  in ( case when isnull(cp.tabelabaseatacado,0) = 0 then  
         '' else (case when isnull(cp.tabelabaseatacado,0)=-1  
        then io.tabela else (select tp3.descricao   

             from tabeladepreco tp3 where tp3.codigo=cp.tabelabaseatacado) end)   
      end )   and isnull(cp.desc_atacado_cor,0)=0
   group by  cp.codigo,cp.nome, ig.chaveunica,ig.cor,ig.tamanho,
    cp.qtparatabelasubstituta,cp.tabelasubstituta,itp.precovenda , itp.precovenda
      Having Sum(io.Quantidade) >= cp.qtparatabelasubstituta

 