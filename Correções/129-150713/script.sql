-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-129-150713'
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


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='caixa' and lower(column_name)='cc')=0 
	begin
	  alter table caixa add cc INT null	 
	end

	exec('
	ALTER  PROCEDURE BalanceteCaixa (@dDataInicial datetime,@dDataFinal datetime,@nLoja int,@nFilial as int,@cc int)

	 AS
	
	SELECT pl.conta, 
		pl.Descricao,dbo.SomaValoresContaCaixa(pl.conta,@nLoja,@nFilial,@dDataInicial,@dDataFinal,@cc) Saldo ,
		fl.NomeFilial
	FROM Planodecontas pl	
		INNER JOIN  filial fl
			on (
		select case when isnull(l.codigolojamatriz,l.codigo)=0 then l.codigo 
			else isnull(l.codigolojamatriz,l.codigo) 
			end  from lojas l 
			where codigo=fl.codigoloja)=pl.Loja and fl.Codigofilial =@nFilial
	ORDER BY dbo.FormataClassificacaoConta(pl.conta)
	')

	exec('	
	ALTER  FUNCTION dbo.SomaValoresContaCaixa (@cConta varchar(20), @nLoja int, @nFilial int, @dDataInicial datetime, @dDataFinal datetime, @cc int)  
	RETURNS money AS  
	BEGIN 
	declare @nValorEntrada money
	declare @nValorSaida money
	declare @OrigemConta varchar(10)
	select @OrigemConta = isnull(origem,''S'') from planodecontas where conta=@cConta and loja=@nLoja

	select @nValorEntrada=sum(valor) from caixa where conta like @cConta + (case when @OrigemConta =''S'' then ''%'' else '''' end) and loja=@nLoja and filial_mov=@nFilial and tipo=''Entrada'' and data >=@dDataInicial and data <=@dDataFinal and isnull(cc,@cc)=@cc
	select @nValorSaida=sum(valor) from caixa where conta like @cConta + (case when @OrigemConta =''S'' then ''%'' else '''' end)  and loja=@nLoja and filial_mov=@nFilial and tipo=''Saída'' and data >=@dDataInicial and data <=@dDataFinal and isnull(cc,@cc)=@cc
	
	return abs(isnull(@nValorEntrada,0) - isnull(@nValorSaida,0))
	
	END')

	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-129-150713'

--select * from syscolumns

