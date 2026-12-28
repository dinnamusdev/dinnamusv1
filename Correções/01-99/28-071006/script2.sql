drop view vw_ContasAreceber
go

create view vw_ContasAreceber

as	

select ar.* , CASE WHEN ar.situacao = 'Q' THEN 'Quitado' 
	        WHEN ar.situacao = 'A' THEN 'Amortizado' 
		WHEN ar.situacao = 'N' THEN 'Pendente' 
	   END Detalhe ,	    
	   case when lj.incidencia=1 
   		     then cast ( datediff(dd,ar.dataresto,getdate())  as varchar) + ' d '
		     else cast ( datediff(mm,ar.dataresto,getdate())  as varchar) + ' m '
	   end atraso,
	   case when datediff(dd,ar.dataresto,getdate()) >0 or  datediff(mm,ar.dataresto,getdate()) >0
 		then
		   case when lj.tipo=1 
	 		     then lj.juros  * (	   case when lj.incidencia=1 
					   		     then datediff(dd,ar.dataresto,getdate()) 
							     else datediff(mm,ar.dataresto,getdate()) 
						   end  ) 
			     else round((lj.juros/100) * ar.valorrestante ,2) * (   case when lj.incidencia=1 
									   		 then datediff(dd,ar.dataresto,getdate()) 
											 else datediff(mm,ar.dataresto,getdate()) 
										    end  ) 
		   end 	
		else
		    0
		end Valor_juros 
from areceber ar
	inner join Lojas Lj
		on lj.codigo=ar.loja
go 


 CREATE VIEW dbo.vw_lote_fabricante
AS
SELECT     dbo.Lotes.idLote, dbo.Lotes.DataFabricacao, dbo.Lotes.DataValidade, dbo.Lotes.Fabricante, dbo.fabricante.nome, dbo.itensorc.descricao, 
                      dbo.itensorc.quantidade, dbo.itensorc.preco, dbo.itensorc.descp, dbo.itensorc.descv, dbo.itensorc.total, dbo.itensorc.codigo, 
                      dbo.itensorc.codprod
FROM         dbo.Lotes INNER JOIN
                      dbo.fabricante ON dbo.Lotes.Fabricante = dbo.fabricante.codigo RIGHT OUTER JOIN
                      dbo.itensorc ON dbo.Lotes.idLote = dbo.itensorc.idLote

  
go