---174-240116

--drop table off_nfce_contigencia
if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_nfce_contigencia')=0 
begin
exec('CREATE TABLE [off_nfce_contigencia] (
	[id] [int] NOT NULL ,
	[id_nfce_config] [int] NULL ,
	[pdv] [int] NULL ,	
	[Entrada] [smalldatetime] null,
	[Saida] [smalldatetime] null,
	[TipoDeEntrada] varchar(10) null,
	CONSTRAINT [PK_off_nfce_contigencia] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='contigencia' and 
	lower(table_name)='off_nfce_pdv')=0 
begin
	alter table off_nfce_pdv add contigencia bit null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ativada' and 
	lower(table_name)='off_nfce_pdv')=0 
begin
	alter table off_nfce_pdv add ativada bit null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='TipoDeSaida' and 
	lower(table_name)='off_nfce_contigencia ')=0 
begin
	alter table off_nfce_contigencia add TipoDeSaida varchar(10) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='nfce_chavedeacesso' and 
	lower(table_name)='off_dadosultimavenda')=0 
begin
	alter table off_dadosultimavenda add nfce_chavedeacesso varchar(44) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='nfce_xml' and 
	lower(table_name)='off_dadosultimavenda')=0 
begin
	alter table off_dadosultimavenda add nfce_xml image null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cliente_cpf_cnpj' and 
	lower(table_name)='off_dadosultimavenda')=0 
begin
	alter table off_dadosultimavenda add cliente_cpf_cnpj varchar(20) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cliente_comanda' and 
	lower(table_name)='off_dadosultimavenda')=0 
begin
	alter table off_dadosultimavenda add cliente_comanda varchar(20) null
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfce_contigencia')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (71, 'off_nfce_contigencia', 'id', null, null, null, null, null, null,null) 
	end
	 
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='numeroprotocolo' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin
	alter table off_nfce_pdv_notas add numeroprotocolo varchar(20) null
end
--drop table off_nfce_inutilizar
if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_nfce_inutilizar')=0 
begin
exec('CREATE TABLE [off_nfce_inutilizar] (
	[id] [int] NOT NULL ,
	[pdv] [int] NULL ,	
	[id_off_pdv_nota] [bigint] NULL ,	
	[ano] varchar(4),
	[cnpj] varchar(20),
	[serie] varchar(3),
	[numeroinicial] varchar(20),
	[numerofinal] varchar(20),
	[justificativa] varchar(100)	
	
	CONSTRAINT [PK_off_nfce_inutilizar] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end



if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfce_inutilizar')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (72, 'off_nfce_inutilizar', 'id', null, null, null, null, null, null,null) 
	end
	 
end


----CRIADO O PERFIL DE ACESSO PARA VENDER NO PDV
DECLARE @PKACESSO INT
declare @codusuario int, @loja varchar(2)
declare lista_usuario cursor for 
SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario

open lista_usuario

fetch next from lista_usuario
into @codusuario,@loja

while @@fetch_status=0
begin
	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='PDV_DIN')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'PDV DINNAMUS',@loja +'.5.33','N','PDV_DIN')

	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='PDV_VDA')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'REALIZAR VENDA',@loja +'.5.33.1','N','PDV_VDA')

	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='PDV_REC')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'REALIZAR RECEBIMENTO',@loja +'.5.33.2','N','PDV_REC')



	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario

if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_DIN')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('PDV DINNAMUS','5.33','PDV_DIN')

if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_VDA')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('REALIZAR VENDA','5.33.1','PDV_VDA')

if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_REC')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('REALIZAR RECEBIMENTO','5.33.2','PDV_REC')


-- alter table off_nfce_pdv drop column numeroprotocolo varchar(20) null