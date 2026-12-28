--SCRIPT PARTE DO PACOTE 169-031015.2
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

/*if(select count(*) from sysobjects where name='FK_ParcVendaCartao_VendasCartao')=0
begin
	ALTER TABLE [dbo].[ParcVendaCartao] ADD CONSTRAINT [FK_ParcVendaCartao_VendasCartao] FOREIGN KEY 
	(
		[CodigoVenda]
	) REFERENCES [VendasCartao] (
		[idunico]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
end*/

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

