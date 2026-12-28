-- Obs Executar o script2 para concluir a atualização

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-100708.1'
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

	-- 0 : Senha / 1 : Biometria / 2 : Senha + Biometria
	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='CLIENTES_FOTO')=0

		CREATE TABLE [CLIENTES_FOTO] (
			[id] [int] IDENTITY (1, 1) NOT NULL ,
			[CodigoCliente] [int] NULL ,
			[Foto] [image] NULL ,
			CONSTRAINT [PK_cliente_foto] PRIMARY KEY  CLUSTERED 
			(
				[id]
			)  ON [PRIMARY] ,
			CONSTRAINT [FK_CLIENTES_FOTO_CLIENTES] FOREIGN KEY 
			(
				[CodigoCliente]
			) REFERENCES [CLIENTES] (
				[idunico]
			) ON DELETE CASCADE  ON UPDATE CASCADE 
		) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

		 

	COMMIT TRAN

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'



end
GO

