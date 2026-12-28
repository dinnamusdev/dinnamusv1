

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-130308.1'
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
	


	CREATE TABLE [dbo].[NotaEmEdicao] (
		[CodigoNota] [bigint] NOT NULL ,
		[Host] [varchar] (255) COLLATE Latin1_General_CI_AS NULL ,
		[DataUltimoAcesso] [smalldatetime] NULL 
	) ON [PRIMARY]

	
	ALTER TABLE [dbo].[NotaEmEdicao] WITH NOCHECK ADD 
		CONSTRAINT [PK_NotaEmEdicao] PRIMARY KEY  CLUSTERED 
		(
			[CodigoNota]
		)  ON [PRIMARY] 

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

--delete from blv_dti where idScriptAtualizacao='1.1-DTI-120308.1'