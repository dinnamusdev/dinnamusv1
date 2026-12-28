

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-080508.1'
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

	CREATE TABLE [Sequencial] (
		[IndiceSequenciamento] [int] IDENTITY (1, 1) NOT NULL ,
		[NomeTabela] [varchar] (100) COLLATE Latin1_General_CI_AS NOT NULL ,
		[Valor] [bigint] NOT NULL ,
		[Data] [datetime] NULL ,
		CONSTRAINT [PK_Sequencial] PRIMARY KEY  CLUSTERED 
		(
			[IndiceSequenciamento]
		)  ON [PRIMARY] 
	) ON [PRIMARY]




	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='Lojas' and sc.name='TipoResetSequencialVenda')=0

		alter table Lojas add TipoResetSequencialVenda int null
		-- 1 Reiniciar diariamente / 2 Reiniciar manual pelo usuário
		

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

--delete from blv_dti where idScriptAtualizacao='1.1-DTI-120308.1'

