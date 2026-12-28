-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-125-280513'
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

	declare @banco varchar(100),@tabela varchar(100)
	declare @caminho varchar(100)

	set @banco = 'principal'
	set @caminho ='E:\DinnamuS\Correções\125-280513\'

	declare lista cursor for		
	select 'NFE_schemas_xml' TABELA
	union
	select 'NFE_schemas_xml_estrutura' 
	union
	select 'NFE_schemas_xml_estrutura_parametros' 
	union
	select 'NFE_schemas_xml_Query'

	open lista
	while 1=1
	begin
		fetch next from lista
		into @tabela

		if @@fetch_status<>0
		   break

		print 'Importando registros tabela : ' + @tabela
		
		exec('delete ' + @tabela + ' where idlayout=9')
		
		exec(  '
		BULK INSERT '+ @banco +'..['+ @tabela +']
		   FROM ''' + @caminho + '' + @tabela + '.txt''
		   WITH
		     (
		        FIELDTERMINATOR = ''$$'',
		        ROWTERMINATOR = ''\n'',
		        FIRE_TRIGGERS
		      )')
	end
	close lista
	deallocate lista
	IF (SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE  TABLE_NAME='NFE_CartaCorrecao')=0
	BEGIN	
	CREATE TABLE [NFE_CartaCorrecao] (
		[id] [int] NOT NULL ,
		[CodigoNfe] [int] NULL ,
		[xCorrecao] [varchar] (4000) COLLATE Latin1_General_CI_AS NULL ,
		[DataHoraEvento] [smalldatetime] NULL ,
		[Protocolo] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[DataRec] [smalldatetime] NULL ,
		CONSTRAINT [PK_NFE_CartaCorrecao] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] ,
		CONSTRAINT [FK_NFE_CartaCorrecao_Nfe_IDE] FOREIGN KEY 
		(
			[CodigoNfe]
		) REFERENCES [Nfe_IDE] (
			[CodigoNFE]
		) ON DELETE CASCADE 
	) ON [PRIMARY]
	END
	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-125-280513'

--select * from syscolumns

