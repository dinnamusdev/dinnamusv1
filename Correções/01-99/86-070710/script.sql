	-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-070710.1'

set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	BEGIN TRANSACTION


	exec('
	create view Estoque_SaldoAnterior
	
	as
	
	select ime1.codprod,ime1.chaveunica,ime1.quantidade,ime1.tipomov,
	(
	select isnull(sum(ime2.quantidade),0)
		from  itensmovestoque ime2	
		where ime2.codprod=ime1.codprod and ime2.chaveunica<ime1.chaveunica and ime2.tipomov=''E''
	) Entradas,
	(
	select isnull(sum(ime2.quantidade),0)
		from  itensmovestoque ime2
		where ime2.codprod=ime1.codprod and ime2.chaveunica<ime1.chaveunica and ime2.tipomov=''S''
	) Saidas
	from itensmovestoque ime1
	')
	
	
	exec('create view Estoque_SaldoPosterior
	
	as
	
	select ime1.codprod,ime1.chaveunica,ime1.quantidade,ime1.tipomov,
	(
	select isnull(sum(ime2.quantidade),0)
		from  itensmovestoque ime2	
		where ime2.codprod=ime1.codprod and ime2.chaveunica>ime1.chaveunica and ime2.tipomov=''E''
	) Entradas,
	(
	select isnull(sum(ime2.quantidade),0)
		from  itensmovestoque ime2
		where ime2.codprod=ime1.codprod and ime2.chaveunica>ime1.chaveunica and ime2.tipomov=''S''
	) Saidas
	from itensmovestoque ime1
	')

	commit	

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end



--select * from blv_dti