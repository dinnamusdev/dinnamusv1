-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-135-100314'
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

	
	if (select count(*) from INFORMATION_SCHEMA.tables where lower(table_name)='off_publicidade')=0
	begin
	exec('
	CREATE TABLE [off_publicidade] (
	[id] [int] NOT NULL ,
	[Imagem] [image] NULL ,
	[Descricao] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ordem] [int] NULL ,
	[ativo] [bit] NULL ,
	[TempoVisivel] [int] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_off_publicidade] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
	) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]
	')
	
	

	EXEC('CREATE TRIGGER Gatilho_off_publicidade_Versionamento ON [dbo].[off_publicidade] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[off_publicidade]
			
		    SET [dbo].[off_publicidade].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.id = [dbo].[off_publicidade].[id]
		  END')
	END


	if(select count(*) from off_tabelasincronismo where NomeTabela='off_publicidade')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (57, 'off_publicidade', 'id', null, null, null, null, 1, null,null) 
	end


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='TefStatus' and 
		lower(table_name)='pagtoorc')=0 
	begin
		alter table pagtoorc add TefStatus varchar(50) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='TefInfo' and 
		lower(table_name)='pagtoorc')=0 
	begin
		alter table pagtoorc add TefInfo varchar(1500) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='TefComandoAtual' and 
		lower(table_name)='pagtoorc')=0 
	begin
		alter table pagtoorc add TefComandoAtual varchar(3) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='Tef_ImprimiuOK' and 
		lower(table_name)='pagtoorc')=0 
	begin
		alter table pagtoorc add Tef_ImprimiuOK varchar(3) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='tef_pasta_req' and 
		lower(table_name)='LOJAS')=0 
	begin
		alter table LOJAS add tef_pasta_req varchar(100) null
	end
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='tef_pasta_resp' and 
		lower(table_name)='LOJAS')=0 
	begin
		alter table LOJAS add tef_pasta_resp varchar(100) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='coo' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add coo varchar(10) null
	end
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='desconto' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add desconto float null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='descontoatacado' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add descontoatacado float null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='momentoimpressao' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add momentoimpressao varchar(30) null
	end

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-135-100314'

