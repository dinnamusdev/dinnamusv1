-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-191009.1'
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

	CREATE TABLE [Vendedor_FaixaComissao] (
		[id] [int] IDENTITY (1, 1) NOT NULL ,
		[CodigoVendedor] [int] NULL ,
		[Faixa] [int] NULL ,
		[ValorInicial] [money] NULL ,
		[ValorFinal] [money] NULL ,
		[Percentual] [money] NULL ,
		CONSTRAINT [PK_Vendedor_FaixaComissao] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] ,
		CONSTRAINT [FK_Vendedor_FaixaComissao_vendedor] FOREIGN KEY 
		(
			[CodigoVendedor]
		) REFERENCES [vendedor] (
			[CHAVEUNICA]
		)
	) ON [PRIMARY]

	
	COMMIT TRAN

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end





