-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-110809.1'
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
	

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='ExibirDadosComplCF')=0 
	  alter table lojas add ExibirDadosComplCF bit null

	COMMIT TRAN

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end





--insert into fiscal_cfop(codigo,descricao) values
---('512', 'VENDA DENTRO DO ESTADO' )
--insert into fiscal_cfop(codigo,descricao) values
--('612', 'VENDA PARA FORA DO ESTADO' )

--update dadosorc set frete=1,seguro=2,outrasdesp=3,valoripi=4,BaseCalcValorIcms=5,valoricms=6,basecalcvaloricmssubst=7,valoricmssubst=8 where codigo=529


alter table dadosorc drop column nota_CFOP 