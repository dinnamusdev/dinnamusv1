-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-108-090312'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='RequisicaoMercadoria' )=0 
	begin
	 CREATE TABLE [RequisicaoMercadoria] (
		[ID] [int] IDENTITY (1, 1) NOT NULL ,
		[DataHoraReq] [smalldatetime] NULL ,
		[CodUsuario] [int] NULL ,
		[CodVendedor] [int] NULL ,
		[CodProd] [int] NULL ,
		[QUANTIDADE] [int] NULL ,
		CONSTRAINT [PK_RequisicaoMercadoria] PRIMARY KEY  CLUSTERED 
		(
			[ID]
		)  ON [PRIMARY] 
	) ON [PRIMARY]

	end

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-98-050911'






