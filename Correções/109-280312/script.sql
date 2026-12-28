-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-109-280312'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto_similar' )=0 
	begin
		
	exec('
	CREATE TABLE [cadproduto_similar] (
	[id] [int] NOT NULL ,
	[cp_chaveunica_produto] [int] NULL ,
	[cp_chaveunica_similar] [int] NULL ,
	CONSTRAINT [PK_cadproduto_similar] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_cadproduto_similar_cadproduto] FOREIGN KEY 
	(
		[cp_chaveunica_produto]
	) REFERENCES [cadproduto] (
		[chaveunica]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
		
	)ON [PRIMARY]')	
	end

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-109-280312'






