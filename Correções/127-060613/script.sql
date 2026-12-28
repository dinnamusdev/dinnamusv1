-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-127-060613'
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

	EXEC('ALTER PROCEDURE BalanceteCaixa (@dDataInicial datetime,@dDataFinal datetime,@nLoja int,@nFilial as int)
	
	 AS
	
	SELECT pl.conta, 
		pl.Descricao,dbo.SomaValoresContaCaixa(pl.conta,@nLoja,@nFilial,@dDataInicial,@dDataFinal) Saldo ,
		fl.NomeFilial
	FROM Planodecontas pl	
		INNER JOIN  filial fl
			on  (
		select case when isnull(l.codigolojamatriz,l.codigo)=0 then l.codigo 
			else isnull(l.codigolojamatriz,l.codigo) 
			end  from lojas l 
			where codigo=fl.codigoloja)=pl.Loja and fl.Codigofilial =@nFilial
	ORDER BY pl.conta')



	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-122-07122012'

--select * from syscolumns

