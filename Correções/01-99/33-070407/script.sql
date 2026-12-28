
use principal
go



declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-070407'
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

CREATE TABLE [DadosEtiquetasClientes] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[Data] [smalldatetime] NULL ,
	CONSTRAINT [PK_DadosEtiquetasClientes] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
 


CREATE TABLE [ItensEtiquetaCliente] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[fkIdDadosEtiq] [int] NULL ,
	[CodigoCliente] [bigint] NULL ,
	CONSTRAINT [PK_ItensEtiquetaCliente] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
 



	


	
	

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

	COMMIT TRAN
end





--delete from blv_dti where idScriptAtualizacao ='1.1-DTI-180706'


