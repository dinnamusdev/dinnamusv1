-- SCRIPT PARTE DA ATUALIZAÇÃO 167-190815

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_modeloimpressoranaofiscal' )=0 
begin
	exec('CREATE TABLE [off_modeloimpressoranaofiscal] (
		[id] [int] NOT NULL ,
		[ModeloImp] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[CodigoAcionarGaveta] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[CodigoAcionarGuilhotina] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[ultimamodificacao] [datetime] null,
		CONSTRAINT [PK_off_modeloimpressoranaofiscal] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] 
	) ON [PRIMARY]')
end 






if not exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Gatilho_off_modeloimpressoranaofiscal_Versionamento]') and OBJECTPROPERTY(id, N'IsTrigger') = 1)
begin
exec('CREATE TRIGGER Gatilho_off_modeloimpressoranaofiscal_Versionamento ON [dbo].[off_modeloimpressoranaofiscal] 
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
  		    UPDATE [dbo].[off_modeloimpressoranaofiscal]
			
		    SET [dbo].[off_modeloimpressoranaofiscal].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.id = [dbo].[off_modeloimpressoranaofiscal].[id]
		  END
')

end

if not exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Gatilho_off_modeloimpressoranaofiscal_RegistrarExcluido]') and OBJECTPROPERTY(id, N'IsTrigger') = 1)
begin
exec('CREATE TRIGGER Gatilho_off_modeloimpressoranaofiscal_RegistrarExcluido  ON [dbo].[off_modeloimpressoranaofiscal] 
		FOR DELETE 
		AS
		
		insert into RegistrosExcluidos(Tabela,Chaveprimaria,Valor,DataExclusao)
		select ''off_modeloimpressoranaofiscal'',''id'',id,getdate() from deleted
')
end


if (select count(*) from off_modeloimpressoranaofiscal where id=1)=0
begin
	INSERT INTO off_modeloimpressoranaofiscal
	                      (id, ModeloImp, CodigoAcionarGaveta, CodigoAcionarGuilhotina)
	VALUES     (1,'Sweda','<27><112><48><12><48>','<27><109>')
end

if (select count(*) from off_modeloimpressoranaofiscal where id=2)=0
begin
	INSERT INTO off_modeloimpressoranaofiscal
	                      (id, ModeloImp, CodigoAcionarGaveta, CodigoAcionarGuilhotina)
	VALUES     (2,'Daruma','<27><112>',null)
end


if (select count(*) from off_modeloimpressoranaofiscal where id=3)=0
begin
	INSERT INTO off_modeloimpressoranaofiscal
	                      (id, ModeloImp, CodigoAcionarGaveta, CodigoAcionarGuilhotina)
	VALUES     (3,'Bematech','<27><118><140>','<27><109>')
end

if (select count(*) from off_modeloimpressoranaofiscal where id=4)=0
begin
	INSERT INTO off_modeloimpressoranaofiscal
	                      (id, ModeloImp, CodigoAcionarGaveta, CodigoAcionarGuilhotina)
	VALUES     (4,'Bematech MP4200-TH','<27><118><140>','<27><109>')
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo where NomeTabela='off_modeloimpressoranaofiscal')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (64, 'off_modeloimpressoranaofiscal', 'id', null, null, null, null, 1, null,null) 
	end
	 
end


