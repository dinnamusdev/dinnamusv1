

Create proc ProcessarEstoque 
@codigovenda as bigint 	

as
--- processar estoque na filial
declare @codigo_venda_filial as bigint
declare @codprod as bigint
declare @quantidade as bigint
declare @filialPreferencial as int

select @filialPreferencial=codigofilial from filial where isnull(preferencialmente,0)=1 and isnull(rateio,0)=1
 
 
select @codigo_venda_filial=codigo 
	from dadosorc 
	where codigovenda=@codigovenda and filial=@filialPreferencial
 

if  isnull(@codigo_venda_filial,0)>0
begin
	declare @dadosmoviestoque_codigo bigint 	
	
	exec GerarDadosMoviEstoque 1 ,@codigo_venda_filial,@filialPreferencial,@dadosmoviestoque_codigo output
	
	declare lista_items cursor for
	select codprod,quantidade from itensorc where codigo=@codigo_venda_filial

	open lista_items

	while 1=1
	begin
		fetch next from lista_items
		into @codprod,@quantidade
		if @@fetch_status<>0
		begin
			break
		end

		exec GerarItensMovEstoque @codprod, @quantidade,@dadosmoviestoque_codigo

		exec MovimentarEstoque @codprod,@filialPreferencial,@quantidade,'S'
	end
	close lista_items
	deallocate lista_items
	

end
