-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-134-270114'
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
	set @caminho ='E:\DinnamuS\Correções\134-270114\'

	
	print 'Importando registros tabela : ' + 'IBPTax.0.0.2.csv'
	
	if (select count(*) from INFORMATION_SCHEMA.tables where lower(table_name)='DeOlhoNoImposto')=0
	begin	
		CREATE TABLE [DeOlhoNoImposto] (
		[codigo] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
		[ex] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
		[tabela] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
		[descricao] [varchar] (500) COLLATE Latin1_General_CI_AS NULL ,
		[aliqNac] [varchar] (10) NULL ,
		[aliqImp] [varchar] (10) NULL ,
		[versao] [varchar] (1) COLLATE Latin1_General_CI_AS NULL ,
		[ultimamodificacao] [datetime] null,
		[id] [int] IDENTITY (1, 1) NOT NULL ,
		CONSTRAINT [PK_DeOlhoNoImposto] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] 
		) ON [PRIMARY]

		 CREATE  INDEX [IX_DeOlhoNoImposto] ON [dbo].[DeOlhoNoImposto]([codigo]) ON [PRIMARY]

		
		exec('CREATE TRIGGER Gatilho_DeOlhoNoImposto_Versionamento ON [dbo].[DeOlhoNoImposto] 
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
  		    UPDATE [dbo].[DeOlhoNoImposto]
			
		    SET [dbo].[DeOlhoNoImposto].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.id = [dbo].[DeOlhoNoImposto].[id]
		  END')

		exec('CREATE TRIGGER Gatilho_DeOlhoNoImposto_RegistrarExcluido  ON [dbo].[DeOlhoNoImposto] 
		FOR DELETE 
		AS
		
		insert into RegistrosExcluidos(Tabela,Chaveprimaria,Valor,DataExclusao)
		select ''DeOlhoNoImposto'',''id'',id,getdate() from deleted')

	end
	
	exec('delete DeOlhoNoImposto ')
	
	exec(  '
	BULK INSERT '+ @banco +'..['+ 'DeOlhoNoImposto' +']
	   FROM ''' + @caminho + '' + 'IBPTax.0.0.2' + '.csv''
	   WITH
	     (
	        FIELDTERMINATOR = '';'',
	        ROWTERMINATOR = ''\r\n'',
	        FIRE_TRIGGERS,FIRSTROW=1,FORMATFILE = ''' + @caminho + '' + 'FORMATO.TXT''
	      )')


	if(select count(*) from INFORMATION_SCHEMA.TABLES 
		where lower(table_name)='off_tabelasincronismo' )>0 
	begin
		if(select count(*) from off_tabelasincronismo where NomeTabela='DeOlhoNoImposto')=0
		begin
			INSERT INTO off_tabelasincronismo
			(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
			VALUES     (58, 'DeOlhoNoImposto', 'id', null, null, null, null, 1, null,null) 
		end
	end
	
	if(select count(*) from INFORMATION_SCHEMA.TABLES 
		where lower(table_name)='off_ExcessaoCampos' )>0 
	begin
		if(select count(*) from off_ExcessaoCampos where NomeTabela='DeOlhoNoImposto')=0
		begin
			INSERT INTO off_ExcessaoCampos
		                      (id, NomeTabela, NomeCampo, TipoCampoOFF)
			VALUES     (89,'DeOlhoNoImposto','ultimamodificacao','timestamp')	
		end
	end
	
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='ncm' and 
		lower(table_name)='itensorc')=0 
	begin
		alter table itensorc add ncm varchar(8) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='itensdevolvidos' and 
		lower(table_name)='ncm')=0 
	begin
		alter table itensdevolvidos add ncm varchar(8) null
	end

--rtrim(ltrim(

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-134-270114'

--select * from syscolumns



 
