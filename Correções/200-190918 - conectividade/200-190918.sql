DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

--SET @BANCO = '%BANCO%'
--SET @CAMINHO ='%CAMINHO-TXT%'


SET @BANCO = 'PRINCIPAL'
SET @CAMINHO ='C:\Users\DSWM\Desktop\'



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='codigobarra' and 
	lower(table_name)='cadproduto_unidadesvenda')=0 
begin	
	alter table cadproduto_unidadesvenda add codigobarra varchar(50)  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='conectividade' and 
	lower(table_name)='caixas')=0 
begin	
	alter table caixas add conectividade bit  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='conectividadeativada' and 
	lower(table_name)='caixas')=0 
begin	
	alter table caixas add conectividadeativada bit  null
end


----CRIADO O PERFIL DE ACESSO PARA VENDER NO PDV
DECLARE @PKACESSO INT
declare @codusuario int, @loja varchar(2)
declare lista_usuario cursor for 
SELECT distinct codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario

open lista_usuario

fetch next from lista_usuario
into @codusuario,@loja

while @@fetch_status=0
begin
	

	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_CFGCON' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Configurar conectividade',@loja +'.5.33.4','N','PDV_CFGCON')


-- update acessousuario set acesso='S' where nomeopcao='PDV_CFGCON'

	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_CFGNFCE' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Configurar NFC-e',@loja +'.5.33.5','N','PDV_CFGNFCE')


exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_CFGPDV' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Configurar PDV',@loja +'.5.33.6','N','PDV_CFGPDV')


exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_HISTCONT' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Historico de contingencias',@loja +'.5.33.7','S','PDV_HISTCONT')


exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_NFCELIST' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'NFC-e Emitidas',@loja +'.5.33.8','S','PDV_NFCELIST')


exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_RESNFCE' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Resumo de NFC-e',@loja +'.5.33.9','S','PDV_RESNFCE')


exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_EXPNFCE' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Exportar NFC-e',@loja +'.5.33.10','S','PDV_EXPNFCE')



	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario



if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_CFGCON')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Configurar conectividade','5.33.4','PDV_CFGCON')

if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_CFGNFCE')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Configurar NFC-e','5.33.5','PDV_CFGNFCE')

if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_CFGPDV')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Configurar PDV','5.33.6','PDV_CFGPDV')


if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_HISTCONT')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Historico de contingencias','5.33.7','PDV_HISTCONT')


if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_NFCELIST')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('NFC-e Emitidas','5.33.8','PDV_NFCELIST')


if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_RESNFCE')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Resumo de NFC-e','5.33.9','PDV_RESNFCE')



if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_EXPNFCE')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Exportar NFC-e','5.33.10','PDV_EXPNFCE')



/*

declare @retorno varchar(100)
exec bulkcopy 'sa','sa','principal',';','c:\cadproduto.txt','cadproduto','chaveunica','<integer>',null,@retorno
print @retorno

*/

declare @ultimoIDTabExcessaoCampo int
select @ultimoIDTabExcessaoCampo=max(id)+1 from off_ExcessaoCampos
--select * from off_tabelas_web
declare @tabela varchar(100)
declare lista cursor for
select nometabela from off_tabelas_web where sincenv=1

open lista

while 1=1
begin
	fetch next from lista
	into @tabela

	if @@fetch_status<>0
           break

	print @tabela
	if (select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME=@tabela and COLUMN_NAME='envweb')=0
	begin
	   exec('alter table ' + @tabela + ' add envweb datetime null' ) 	
	end
	if (select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME=@tabela and COLUMN_NAME='sincwebok')=0
	begin
	   exec('alter table ' + @tabela + ' add sincwebok datetime null' ) 	
	end

	if(select count(*) from off_ExcessaoCampos where nometabela=@tabela and nomecampo='envweb')=0
	begin
		insert into off_ExcessaoCampos(id,nometabela,nomecampo,TipoCampoOFF) values (@ultimoIDTabExcessaoCampo,@tabela,'envweb','timestamp')
		set @ultimoIDTabExcessaoCampo=@ultimoIDTabExcessaoCampo+1
	end	

	if(select count(*) from off_ExcessaoCampos where nometabela=@tabela and nomecampo='sincwebok')=0
	begin
		insert into off_ExcessaoCampos(id,nometabela,nomecampo,TipoCampoOFF) values (@ultimoIDTabExcessaoCampo,@tabela,'sincwebok','timestamp')
		set @ultimoIDTabExcessaoCampo=@ultimoIDTabExcessaoCampo+1
	end	

end
close lista 
deallocate lista



if(select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME='off_tabelas_web')=0
begin
exec('
CREATE TABLE [off_tabelas_web] (
	[ok] [bit] NULL ,
	[id] [int] NOT NULL ,
	[NomeTabela] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChavePrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChaveEstrangeira] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[TabelaPrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[CampoTabelaPrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChavePrimariaIdentidade] [bit] NULL ,
	[SincRec] [bit] NULL ,
	[SincEnv] [bit] NULL ,
	[UsarCampoSinc] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]')
end 

if(select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME='off_pdv_dsw')=0
begin
exec('
CREATE TABLE [off_pdv_dsw] (
	[id] [bigint] NOT NULL ,
	[ultimoacesso] [timestamp] NULL ,
	[contadoracesso] [int] NULL ,
	CONSTRAINT [PK_off_pdv_dsw] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME='off_pdv_dsw_boletos')=0
begin
exec('CREATE TABLE [off_pdv_dsw_boletos] (
	[id] [bigint] NOT NULL ,
	[boletoaberto] [image] NULL ,
	[boletopago] [image] NULL ,
	[pdf] [image] NULL ,
	CONSTRAINT [PK_off_pdv_dsw_boletos] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]
')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME='off_pdv_rest_hospedagem')=0
begin
exec('CREATE TABLE [off_pdv_rest_hospedagem] (
	[id] [int] NOT NULL ,
	[idcontrato] [int] NULL ,
	[servAppIP] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[servInfraIP] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_off_rest_hospedagem] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME='off_pdv_rest_proxy')=0
begin
exec('CREATE TABLE [off_pdv_rest_proxy] (
	[id] [int] NOT NULL ,
	[endereco] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL ,
	[inicializado] [bit] NULL ,
	[qtconexaodia] [int] NULL ,
	[intervaloentreconexoes] [int] NULL ,
	[enviarlog] [bit] NULL ,
	[liberarnopagto] [bit] NULL ,
	[exibirliberacao] [bit] NULL ,
	CONSTRAINT [PK_off_pdv_rest_proxy] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME='off_pdv_rest_servicos_app')=0
begin
exec('
CREATE TABLE [off_pdv_rest_servicos_app] (
	[id] [int] NOT NULL ,
	[descricao] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[uri] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL ,
	[nomegrupo] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_off_pdv_rest_servicos_app] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS  where TABLE_NAME='off_pdv_rest_servicos_infra')=0
begin
exec('
CREATE TABLE [off_pdv_rest_servicos_infra] (
	[id] [int] NOT NULL ,
	[descricao] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[uri] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL ,
	[nomegrupo] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_off_pdv_rest_servicos_infra] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end

if( select count(*) from off_tabelasincronismo where nometabela='off_pdv_rest_hospedagem')=0 
begin
	insert into off_tabelasincronismo(id,nometabela,chaveprimaria) values (87,'off_pdv_rest_hospedagem','id')

end

if( select count(*) from off_tabelasincronismo where nometabela='off_pdv_rest_servicos_app')=0 
begin
	insert into off_tabelasincronismo(id,nometabela,chaveprimaria) values (88,'off_pdv_rest_servicos_app','id')

end

if( select count(*) from off_tabelasincronismo where nometabela='off_pdv_rest_servicos_infra')=0 
begin
	insert into off_tabelasincronismo(id,nometabela,chaveprimaria) values (89,'off_pdv_rest_servicos_infra','id')

end

if( select count(*) from off_tabelasincronismo where nometabela='off_pdv_rest_proxy')=0 
begin
	insert into off_tabelasincronismo(id,nometabela,chaveprimaria) values (90,'off_pdv_rest_proxy','id')

end

if( select count(*) from off_tabelasincronismo where nometabela='off_pdv_dsw_boletos')=0 
begin
	insert into off_tabelasincronismo(id,nometabela,chaveprimaria) values (91,'off_pdv_dsw_boletos','id')

end

if( select count(*) from off_tabelasincronismo where nometabela='off_pdv_dsw')=0 
begin
	insert into off_tabelasincronismo(id,nometabela,chaveprimaria) values (92,'off_pdv_dsw','id')

end

---select * from off_tabelasincronismo where nometabela='off_tabelas_web'
if( select count(*) from off_tabelasincronismo where nometabela='off_tabelas_web')=0 
begin
	insert into off_tabelasincronismo(id,nometabela,chaveprimaria,sincrec) values (93,'off_tabelas_web','id',1)

end
 

DELETE FROM off_tabelas_web
--WHERE     idlayout=11 and id=110
exec(  '
BULK INSERT '+ @BANCO +'..[off_tabelas_web]
   FROM ''' + @CAMINHO + '' + 'off_tabelas_web.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')


exec('update off_tabelas_web set ultimamodificacao=getdate()')


--select * from off_tabelas_web order  by id