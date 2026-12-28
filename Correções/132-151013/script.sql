-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-132-151013'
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


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='licenca_aplicacao')=0 
	begin
	  CREATE TABLE [LICENCA_APLICACAO] (
		[IDCONTRATO] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[LICENCA] [image] NULL ,
		[LICENCA_STATUS] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[VALIDADE] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
		[DATAACESSO] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,		
	) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]
	
	end

	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 