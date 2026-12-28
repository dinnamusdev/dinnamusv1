-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-111-170412'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	BEGIN TRANSACTION
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	exec('

		ALTER  FUNCTION QtPedidoDoProduto (@ChaveUnica int, @dDataInicial as datetime, @dDataFinal as datetime)  
		RETURNS Money
		
		 as
		
		BEGIN 
		
		declare @nTotalVenda as money

		select @nTotalVenda=sum(quantidade) from itensped inner join dadosped on dadosped.codigo=itensped.codigo where codprod = @ChaveUnica  and dadosped.data >=@dDataInicial and dadosped.data <=@dDataFinal and dadosped.recebido=''S''
		
		return @nTotalVenda
		
		END

	')		 

	exec('
	ALTER  FUNCTION UltimaQtPedidoDoProduto (@ChaveUnica int, @dDataInicial as datetime, @dDataFinal as datetime)  
		RETURNS money
		
		 as
		
		BEGIN 
		
		declare @UltimaCompra as money
		select  top 1 @UltimaCompra=itensped.quantidade from itensped inner join dadosped on dadosped.codigo=itensped.codigo where codprod = @ChaveUnica  and dadosped.data >=@dDataInicial and dadosped.data <=@dDataFinal and dadosped.recebido=''S'' order by  dadosped.codigo desc
		
		return @UltimaCompra
		END

	')

	exec('
		ALTER  FUNCTION UltimoPrecoPedidoDoProduto (@ChaveUnica int, @dDataInicial as datetime, @dDataFinal as datetime)  
		RETURNS money
		
		 as
		
		BEGIN 
		
		declare @UltimaCompra as money
		select  top 1 @UltimaCompra=itensped.preco from itensped inner join dadosped on dadosped.codigo=itensped.codigo where codprod = @ChaveUnica  and dadosped.data >=@dDataInicial and dadosped.data <=@dDataFinal and dadosped.recebido=''S'' order by dadosped.data desc
		
		return @UltimaCompra
		END

	')
	exec('
	ALTER  FUNCTION ValorPedidoDoProduto (@ChaveUnica int, @dDataInicial as datetime, @dDataFinal as datetime)  
		RETURNS Money
		
		 as
		
		BEGIN 
		
		declare @nTotalVenda as money
		select @nTotalVenda=sum(total) from itensped inner join dadosped on dadosped.codigo=itensped.codigo where codprod = @ChaveUnica  and dadosped.data >=@dDataInicial and dadosped.data <=@dDataFinal and dadosped.recebido=''S''
		
		return @nTotalVenda
		
		END



	')

	if(select count(*) from sysobjects where name='UltimaDataPedidoDoProduto')>0
	begin
		drop function UltimaDataPedidoDoProduto
	end

	exec('

		create   FUNCTION UltimaDataPedidoDoProduto (@ChaveUnica int, @dDataInicial as datetime, @dDataFinal as datetime)  
		RETURNS datetime
		
		 as
		
		BEGIN 
		
		declare @UltimaCompra as datetime
		select @UltimaCompra= max(dadosped.data)  from itensped inner join dadosped on dadosped.codigo=itensped.codigo where codprod = @ChaveUnica  and dadosped.data >=@dDataInicial and dadosped.data <=@dDataFinal and dadosped.recebido=''S'' 
		
		return @UltimaCompra
		END

	')

	exec('ALTER  VIEW dbo.VendasEComprasPorProduto
AS
SELECT     dbo.ValorVendaLiquidaDoProduto(dbo.itensgradeproduto.chaveunica, dbo.ParRelatorios.datai, dbo.ParRelatorios.dataf) AS ValorVendaLiquida, 
                      dbo.QtdVendaDoProduto(dbo.itensgradeproduto.chaveunica, dbo.ParRelatorios.datai, dbo.ParRelatorios.dataf) AS QuantidadeVendida, 
                      dbo.ValorPedidoDoProduto(dbo.itensgradeproduto.chaveunica, dbo.ParRelatorios.datai, dbo.ParRelatorios.dataf) AS ValorPedido, 
                      dbo.QtPedidoDoProduto(dbo.itensgradeproduto.chaveunica, dbo.ParRelatorios.datai, dbo.ParRelatorios.dataf) AS QtPedida, 
                      dbo.itensgradeproduto.chaveunica, dbo.cadproduto.grupo, dbo.UltimaQtPedidoDoProduto(dbo.itensgradeproduto.chaveunica, dbo.ParRelatorios.datai, 
                      dbo.ParRelatorios.dataf) AS ultimaQuantidade, dbo.UltimoPrecoPedidoDoProduto(dbo.itensgradeproduto.chaveunica, dbo.ParRelatorios.datai, 
                      dbo.ParRelatorios.dataf) AS UltimoPrecoCompra,
			dbo.UltimaDataPedidoDoProduto(dbo.itensgradeproduto.chaveunica, dbo.ParRelatorios.datai, 
                      dbo.ParRelatorios.dataf) AS UltimaDataPedidoCompra
FROM         dbo.cadproduto INNER JOIN
                      dbo.itensgradeproduto ON dbo.cadproduto.chaveunica = dbo.itensgradeproduto.codigo INNER JOIN
                      dbo.ParRelatorios ON dbo.cadproduto.loja = dbo.ParRelatorios.codigo
')

exec('

')


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-110-140412'






