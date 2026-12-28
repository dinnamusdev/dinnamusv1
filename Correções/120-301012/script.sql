-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-120-301012'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='smtp_servidor')=0 
	begin
	  alter table lojas add SMTP_Servidor varchar(100) null	 
	end


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='SMTP_Port')=0 
	begin
	  alter table lojas add SMTP_Port varchar(100) null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='SMTP_UserName')=0 
	begin
	  alter table lojas add SMTP_UserName varchar(100) null	 
	end


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='SMTP_Password')=0 
	begin
	  alter table lojas add SMTP_Password  varchar(100) null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='SMTP_Autenticar')=0 
	begin
	  alter table lojas add SMTP_Autenticar bit null	 
	end


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='SMTP_SSL')=0 
	begin
	  alter table lojas add SMTP_SSL  bit null	 
	end


	if(select count(*) from INFORMATION_SCHEMA.tables where lower(table_name)='NFE_XmlTransmitidos' )=0 
	begin
	CREATE TABLE [NFE_XmlTransmitidos] (
		[id] [int] NOT NULL ,
		[CodigoNFe_IDe] [int] NULL ,
		[xml] [image] NULL ,
		CONSTRAINT [PK_NFE_XmlTransmitidos] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] ,
		CONSTRAINT [FK_NFE_XmlTransmitidos_Nfe_IDE] FOREIGN KEY 
		(
			[CodigoNFe_IDe]
		) REFERENCES [Nfe_IDE] (
			[CodigoNFE]
		)
	) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]
	end




	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-110-140412'






--select * from syscolumns