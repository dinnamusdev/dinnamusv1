
--SCRIPT PARTE DO PACOTE 169-031015
DECLARE @MAIOR_CODIGO_AUDITORIA BIGINT
DECLARE @CODIGOPDVONLINE VARCHAR(2) 
DECLARE @DADOSDAFILIAL VARCHAR(100)
DECLARE @LOJAATUAL VARCHAR(10)
DECLARE @DEFAULT VARCHAR(200)
DECLARE @GATILHO VARCHAR(200)
DECLARE @PK VARCHAR(200)
DECLARE @TABELA VARCHAR(100)
DECLARE @PKTABELA VARCHAR(100)
SET @TABELA ='AUDITORIA'
SET @PKTABELA='CODIGO'

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='LOJA' and 
	lower(table_name)='AUDITORIA')>0
begin
	EXEC('IF (SELECT COUNT(*) FROM AUDITORIA WHERE LOJA >0)>0
	BEGIN
	  RAISERROR (''NÃO É POSSIVEL RODAR ESTE SCRIPT NOVAMENTE. CONTATO O DESENVOLVIMENTO'', 16, 1)
	  RETURN
	END')
END
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='registro_excluido' and 
	lower(table_name)='cheques')=0 
begin
	alter table cheques add registro_excluido bit null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='registro_excluido' and 
	lower(table_name)='areceber')=0 
begin
	alter table areceber add registro_excluido bit null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='registro_excluido' and 
	lower(table_name)='vendascartao')=0 
begin
	alter table vendascartao add registro_excluido bit null
end


IF(SELECT COUNT(*) FROM SYSOBJECTS WHERE NAME= 'BASE64_DECODE' and xtype ='FN')=0
BEGIN

EXEC ('
CREATE FUNCTION dbo.BASE64_DECODE
(
	@MimeText VARCHAR(8000)
)
RETURNS VARCHAR(6000)
AS

BEGIN
-- © 2006 Peter Larsson, Developer Workshop, all rights reserved

	DECLARE @Characters VARCHAR(64), @Index SMALLINT,
		@m1 TINYINT, @m2 TINYINT, @m3 SMALLINT, @m4 SMALLINT,
		@p1 TINYINT, @p2 TINYINT, @p3 TINYINT,
		@PlainText VARCHAR(6000), @Paddings TINYINT

	SELECT	@Characters = ''ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'',
		@MimeText = REPLACE(REPLACE(@MimeText, CHAR(13), ''''), CHAR(10), ''''),
		@Index = DATALENGTH(@MimeText) - 3,
		@Paddings = DATALENGTH(@MimeText) - DATALENGTH(REPLACE(@MimeText, ''='', '''')),
		@PlainText = ''''

	WHILE @Index > 0
		SELECT	@m1 = CHARINDEX(CAST(SUBSTRING(@MimeText, @Index, 1) AS BINARY(1)), CAST(@Characters AS BINARY(64))) - 1,
			@m2 = CHARINDEX(CAST(SUBSTRING(@MimeText, @Index + 1, 1) AS BINARY(1)), CAST(@Characters AS BINARY(64))) - 1,
			@m3 = CHARINDEX(CAST(SUBSTRING(@MimeText, @Index + 2, 1) AS BINARY(1)), CAST(@Characters AS BINARY(64))) - 1,
			@m4 = CHARINDEX(CAST(SUBSTRING(@MimeText, @Index + 3, 1) AS BINARY(1)), CAST(@Characters AS BINARY(64))) - 1,
			@p1 = (@m1 & 63) * 4 + (@m2 & 48) / 16,
			@p2 = (@m2 & 15) * 16 + (@m3 & 60) / 4,
			@p3 = (@m3 & 3) * 64 + (@m4 & 63),
			@PlainText = CHAR(@p1) + CHAR(@p2) + CHAR(@p3) + @PlainText,
			@Index = @Index - 4

	RETURN	LEFT(@PlainText, DATALENGTH(@PlainText) - @Paddings)
END')

END


SELECT @DADOSDAFILIAL = isnull(dadosdafilial,'') FROM SINCRONISMO_DADOSFILIAL 
if @DADOSDAFILIAL<>'' 
begin

	set @DADOSDAFILIAL = dbo.BASE64_DECODE(@DADOSDAFILIAL)
	declare @pos_pontovirgula int
	--print @DADOSDAFILIAL
	set @pos_pontovirgula = charindex(';',@DADOSDAFILIAL)
	--print cast(@pos_pontovirgula as varchar)
	if @pos_pontovirgula>0 
	begin
		set @DADOSDAFILIAL= substring(@DADOSDAFILIAL,1,@pos_pontovirgula-1)
		set @LOJAATUAL = rtrim(ltrim(replace(@DADOSDAFILIAL,'CODIGOLOJA:','')))
	end
end
if @LOJAATUAL=''
begin
	RAISERROR ('NÃO FOI DEFINIDO UMA LOJA PADRÃO NESTE BANCO. ATUALIZAÇÃO NÃO REALIZADA', 16, 1)
	RETURN

end

SELECT @CODIGOPDVONLINE =CAST(ISNULL(CODIGO_PDV_ONLINE,0) AS VARCHAR(2)) FROM LOJAS WHERE CODIGO=@LOJAATUAL

IF @CODIGOPDVONLINE=0 
BEGIN
	SET @CODIGOPDVONLINE=99	
	UPDATE LOJAS SET CODIGO_PDV_ONLINE = @CODIGOPDVONLINE WHERE CODIGO=@LOJAATUAL

END


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='LOJA' and 
	lower(table_name)='AUDITORIA')=0
begin
	 ALTER TABLE AUDITORIA ADD LOJA INT NULL
end

-- VERIFICAR SE A TABELA POSSUE ALGUM CAMPO DEFAULT

SELECT @DEFAULT=ISNULL(NAME,'') FROM SYSOBJECTS WHERE PARENT_OBJ
IN
(
SELECT ID FROM SYSOBJECTS WHERE NAME= @TABELA--'TESTE_ID'
) AND XTYPE='D'

IF @DEFAULT<>'' 
BEGIN
	EXEC('ALTER TABLE '+  @TABELA +' DROP CONSTRAINT ' + @DEFAULT)
END


SELECT @PK=ISNULL(NAME,'') FROM SYSOBJECTS WHERE PARENT_OBJ
IN
(
SELECT ID FROM SYSOBJECTS WHERE NAME= @TABELA --'TESTE_ID'
) AND XTYPE='PK'

IF @PK<>''
BEGIN
	EXEC('ALTER TABLE '+ @TABELA +' DROP CONSTRAINT  ' + @PK)
END

SELECT @GATILHO = ISNULL(NAME,'') FROM SYSOBJECTS WHERE PARENT_OBJ IN
(
	SELECT ID FROM SYSOBJECTS WHERE NAME=@TABELA --'TESTE_ID' 
)       AND XTYPE='TR'

IF @GATILHO <>''
BEGIN
	EXEC('ALTER TABLE '+ @TABELA +' DISABLE TRIGGER  ' + @GATILHO)
END


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)= + @PKTABELA + '_BACKUP' and 
	lower(table_name)=@TABELA)=0 
begin

	EXEC('alter table '+  @TABELA  + ' add '+ @PKTABELA +'_BACKUP BIGINT NOT NULL DEFAULT(0)')
end


SELECT @MAIOR_CODIGO_AUDITORIA=ISNULL(MAX(CODIGO),0) FROM AUDITORIA
IF @MAIOR_CODIGO_AUDITORIA>0
BEGIN
   IF (SELECT COUNT(*) FROM SEQUENCIALTABELAS WHERE NOMETABELA='AUDITORIA')>0
	BEGIN
	   UPDATE SEQUENCIALTABELAS SET VALOR=@MAIOR_CODIGO_AUDITORIA WHERE NOMETABELA='AUDITORIA'
	END
   ELSE
	BEGIN	
            INSERT INTO SEQUENCIALTABELAS(NOMETABELA,VALOR) VALUES ('AUDITORIA',@MAIOR_CODIGO_AUDITORIA)
	END
END

--EXEC('UPDATE '+ @TABELA  +' SET ID_BACKUP = '+  @LOJAATUAL + '0'+  CAST(@CODIGOPDVONLINE AS VARCHAR) +'0' + @PKTABELA + '')
EXEC ('UPDATE '+ @TABELA  +' SET LOJA='+ @LOJAATUAL +','+ @PKTABELA +'_BACKUP = '''+  @LOJAATUAL + '0'+  @CODIGOPDVONLINE  +'0''' + '+CAST(' + @PKTABELA + ' AS VARCHAR)')


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=@PKTABELA and 
	lower(table_name)=@TABELA)<>0 
begin
	EXEC('alter table '+ @TABELA +' DROP COLUMN '+ @PKTABELA)
end

PRINT( 'exec sp_rename ''' + @tabela  + '.['+ @PKTABELA +'_BACKUP]'', ''' + @PKTABELA + ''', ''COLUMN''')	

exec( 'exec sp_rename ''' + @tabela  + '.['+ @PKTABELA +'_BACKUP]'', ''' + @PKTABELA + ''', ''COLUMN''')	

IF @GATILHO <>''
BEGIN
	EXEC('ALTER TABLE ' + @TABELA + ' ENABLE TRIGGER  ' + @GATILHO)
END

EXEC('ALTER TABLE '+  @TABELA +' ADD CONSTRAINT PK_'+ @PKTABELA +' PRIMARY KEY CLUSTERED('+ @PKTABELA +')')



SELECT @DEFAULT=ISNULL(NAME,'') FROM SYSOBJECTS WHERE PARENT_OBJ
IN
(
SELECT ID FROM SYSOBJECTS WHERE NAME=@tabela
) AND XTYPE='D'

IF @DEFAULT<>'' 
BEGIN
	EXEC('ALTER TABLE '+ @tabela +  ' DROP CONSTRAINT ' + @DEFAULT)
END


if(select count(*) from off_tabelasincronismo where NomeTabela='auditoria')>0
begin
	update	off_tabelasincronismo set sincenv=1 , chaveprimariaidentidade=null where nometabela='auditoria'
end

/*
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=  'recebimento' and 
	lower(table_name)='off_dadosultimavenda')=0 
begin

	EXEC('alter table off_dadosultimavenda add recebimento bit null')
end


if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_dadosultimavenda_recebimento')=0 
begin
exec('
	CREATE TABLE [off_dadosultimavenda_recebimento] (
		[id] [bigint] NOT NULL ,
		[CodigoUltimaVenda] [bigint] NULL ,
		[DadosRecebimento] varchar(8000) null
		CONSTRAINT [PK_off_dadosultimavenda_recebimento] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] 
	) ON [PRIMARY]')
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo where NomeTabela='off_dadosultimavenda_recebimento')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (65, 'off_dadosultimavenda_recebimento', 'id', 'CodigoUltimaVenda', 'off_dadosultimavenda', 'CodigoUltimaVenda', null, null, null,null) 
	end
	 
end
  
----CRIADO O PERFIL DE ACESSO DE EXTORNO DE BAIXA DO CREDIARIO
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
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='CancelarBxCred')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Cancelar Baixar do Crediario',@loja +'.3.77','N','CancelarBxCred')


	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario

if (select count(*) from modulosdisponiveis where  opcaomenu='CancelarBxCred')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Cancelar Baixar do Crediario','3.77','CancelarBxCred')



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=  'juros_residual' and 
	lower(table_name)='areceber')=0 
begin

	EXEC('alter table areceber add juros_residual money null')
end


 

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=  'mora_perc' and 
	lower(table_name)='lojas')=0 
begin

	EXEC('alter table lojas add mora_perc money null')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=  'mora' and 
	lower(table_name)='baixarec')=0 
begin

	EXEC('alter table baixarec add mora money null')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=  'pago_no_juro' and 
	lower(table_name)='baixarec')=0 
begin

	EXEC('alter table baixarec add pago_no_juro money null')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=  'pago_no_capital' and 
	lower(table_name)='baixarec')=0 
begin

	EXEC('alter table baixarec add pago_no_capital money null')
end


if(select count(*) from INFORMATION_SCHEMA.ROUTINES 
	where lower(specific_name)=  'sp_Crediario_Listar')=1 
begin

	EXEC('drop procedure sp_Crediario_Listar')
end

exec('
CREATE Procedure sp_Crediario_Listar
@nLojaAtual int,
@nCodigoCliente bigint,
@StatusVencimento varchar(20),
@Situacao varchar(30),
@VencimentoInicial smalldatetime,
@VencimentoFinal smalldatetime,
@EmissaoInicial smalldatetime,
@EmissaoFinal smalldatetime
as
--DECLARE @SITUACAO VARCHAR(30)
--SET @SITUACAO  =

 select cl.nome nomecliente,ar.*, CASE WHEN ar.situacao = ''Q'' THEN ''Quitado'' 
	        WHEN ar.situacao = ''A'' THEN ''Amortizado''  
		WHEN ar.situacao = ''N'' THEN ''Pendente''  
	   END Detalhe , 
 	    datediff(dd,ar.vencimento,getdate())    atraso, 
	   case when datediff(dd,ar.dataresto,getdate()) > 0   
   		     then ''VENCIDA''  
		     else ''A_VENCER''  
	   end status_venc,    	 
	   case when datediff(dd,ar.vencimento,getdate()) >0   
 		then 
		  round( ((lj.juros/100) * ar.valorrestante ) *   datediff(dd,ar.dataresto,getdate())   ,2) + isnull(ar.juros_residual,0)   
		else 
		    0  
		end Valor_juros,  
	   case when datediff(dd,ar.vencimento,getdate()) >0 
 		then 
			ar.valorrestante + round( ((lj.juros/100) * ar.valorrestante) *   datediff(dd,ar.dataresto,getdate())   ,2)  + + isnull(ar.juros_residual,0) 
		else 
		    ar.valorrestante  
		end Valor_com_juros, 
	  (select isnull(sum(valorpago),0) from baixarec br where br.codigo=ar.codigo and recibo<>''C''  ) Valor_Pago,                        
          (select isnull(sum(desconto),0) from baixarec br where br.codigo=ar.codigo and recibo<>''C''  ) Desconto                        
from areceber ar 
	inner join Lojas Lj 
		on lj.codigo=ar.loja  
	inner join clientes cl
		on cl.codigo=ar.codcliente
where 	
isnull(ar.registro_excluido,0)=0  and 

ar.codcliente= case when @nCodigoCliente =0 then ar.codcliente else @nCodigoCliente end and 

ar.loja= @nLojaAtual and

@StatusVencimento =  
case 
  when isnull(@StatusVencimento,'''')='''' then @StatusVencimento
  when datediff(d,ar.dataresto,getdate())>0 then ''VENCIDA''
  else  ''A VENCER''
end
                   
and @situacao LIKE ''%'' + ar.situacao  +''%'' 
and ar.vencimento >= (case when @VencimentoInicial is null OR @VencimentoInicial=''1900-01-01 00:00:00.000'' then ar.vencimento  else @VencimentoInicial end)
and ar.vencimento <=(case when @VencimentoFinal is null OR @VencimentoFinal=''1900-01-01 00:00:00.000'' then ar.vencimento  else @VencimentoFinal end)
and ar.emissao >= (case when @EmissaoInicial is null OR @EmissaoInicial =''1900-01-01 00:00:00.000'' then ar.emissao  else @EmissaoInicial end)
and ar.emissao <=(case when @EmissaoFinal is null OR @EmissaoFinal=''1900-01-01 00:00:00.000'' then ar.emissao  else @EmissaoFinal end)')

--//aumentar campos
alter table chequesorcamento alter column numero varchar(100) null 

alter table chequesorcamento alter column orc varchar(100) null 

if(select count(*) from sysobjects where name='FK_ParcVendaCartao_VendasCartao')>0
begin
   ALTER TABLE ParcVendaCartao DROP CONSTRAINT FK_ParcVendaCartao_VendasCartao
end

if(select count(*) from sysobjects where name='PK_VendasCartao')>0
begin
  ALTER TABLE vendascartao drop CONSTRAINT  PK_VendasCartao
end

alter table vendascartao alter column idunico bigint not null 

if(select count(*) from sysobjects where name='PK_VendasCartao')=0
begin
   aLTER TABLE vendascartao add CONSTRAINT  PK_VendasCartao Primary Key(idunico)
end

alter table vendascartao alter column doc varchar(100) null 

alter table vendascartao alter column CodigoVenda bigint null 

if(select count(*) from sysobjects where name='ChavePrimaria_ParcVendaCartao')>0
begin
  ALTER TABLE parcvendacartao drop CONSTRAINT  ChavePrimaria_ParcVendaCartao
end

alter table parcvendacartao alter column CodigoID bigint not null 

if(select count(*) from sysobjects where name='ChavePrimaria_ParcVendaCartao')=0
begin
   aLTER TABLE parcvendacartao add CONSTRAINT  ChavePrimaria_ParcVendaCartao Primary Key(CodigoID)
end
----- ALTERAR CHAVE ESTRANGEIRA



alter table parcvendacartao alter column CodigoVenda bigint not null 


alter table cheques alter column numero varchar(100) null 

alter table cheques alter column orc varchar(100) null 

if(SELECT COUNT(*) FROM SYSINDEXES WHERE NAME='IX_DadosMoviEstoque_CodigoVenda_CodMov')>0
begin
   DROP INDEX dadosmoviestoque.IX_DadosMoviEstoque_CodigoVenda_CodMov		
end

alter table dadosmoviestoque alter column codigovenda bigint null 

if(SELECT COUNT(*) FROM SYSINDEXES WHERE NAME='IX_DadosMoviEstoque_CodigoVenda_CodMov')=0
begin

CREATE INDEX IX_DadosMoviEstoque_CodigoVenda_CodMov
   ON DadosMoviEstoque (codigovenda,codmov)
 
end


EXEC('
ALTER view vw_ContasAreceber

as	

select ar.* , CASE WHEN ar.situacao = ''Q'' THEN ''Quitado'' 
	        WHEN ar.situacao = ''A'' THEN ''Amortizado'' 
		WHEN ar.situacao = ''N'' THEN ''Pendente''
	   END Detalhe ,	    
	   case when lj.incidencia=1 
   		     then cast ( datediff(dd,ar.dataresto,getdate())  as varchar) + '' d ''
		     else cast ( datediff(mm,ar.dataresto,getdate())  as varchar) + '' m ''
	   end atraso,
	   case when datediff(dd,ar.dataresto,getdate()) >0 or  datediff(mm,ar.dataresto,getdate()) >0
 		then
		   case when lj.tipo=1 
	 		     then lj.juros  * (	   case when lj.incidencia=1 
					   		     then datediff(dd,ar.dataresto,getdate()) 
							     else datediff(mm,ar.dataresto,getdate()) 
						   end  ) 
			     else round((lj.juros/100) * ar.valorrestante ,2) * (   case when lj.incidencia=1 
									   		 then datediff(dd,ar.dataresto,getdate()) 
											 else datediff(mm,ar.dataresto,getdate()) 
										    end  ) 
		   end 	
		else
		    0
		end Valor_juros 
from areceber ar
	inner join Lojas Lj
		on lj.codigo=ar.loja
')

*/