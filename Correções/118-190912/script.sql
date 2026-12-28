-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-118-190912'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='NFC_Ativar')=0 
	begin
	  alter table lojas add NFC_Ativar bit null	 
	end

	if(select count(*) from sysobjects where xtype='U' and lower(name)='NFC_Consumidor')=0 
	begin
		CREATE TABLE [NFC_Consumidor] (
			[IdConsumidor] [varchar] (20) COLLATE Latin1_General_CI_AS NOT NULL ,
			[Nome] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
			[Fone] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
			[CEP] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
			[Endereco] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
			[Numero] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
			[Complemento] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
			[Bairro] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
			[Cidade] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
			[UF] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
			CONSTRAINT [PK_nfc_consumidor] PRIMARY KEY  CLUSTERED 
			(
				[IdConsumidor]
			)  ON [PRIMARY] 
		) ON [PRIMARY]
	end

	if(select count(*) from sysobjects where xtype='U' and lower(name)='NFC_NOTA')=0 
	begin
		CREATE TABLE [NFC_NOTA] (
			[id] [int] NOT NULL ,
			[Loja] [int] NULL ,
			[IdECF] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
			[COO] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
			[DATA] [smalldatetime] NULL ,
			[VALOR] [float] NULL ,
			[IDConsumidor] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
			[CodigoNotaSistema] [int] NULL ,
			CONSTRAINT [PK_NFC_NOTA] PRIMARY KEY  CLUSTERED 
			(
				[id]
			)  ON [PRIMARY] ,
			CONSTRAINT [FK_NFC_NOTA_NFC_Consumidor] FOREIGN KEY 
			(
				[IDConsumidor]
			) REFERENCES [NFC_Consumidor] (
				[IdConsumidor]
			)
		) ON [PRIMARY]
	end


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-110-140412'






