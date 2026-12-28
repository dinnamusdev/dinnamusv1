-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-124-160513'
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

	set @banco = 'principal_nr'
	set @caminho ='E:\DinnamuS\Correções\124-160513\'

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
		
		exec('delete ' + @tabela + ' where idlayout=8')
		
		exec(  '
		BULK INSERT '+ @banco +'..['+ @tabela +']
		   FROM ''' + @caminho + '' + @tabela + '.txt''
		   WITH
		     (
		        FIELDTERMINATOR = '';'',
		        ROWTERMINATOR = ''\n'',
		        FIRE_TRIGGERS
		      )')
	end
	close lista
	deallocate lista
	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-124-160513'

--select * from syscolumns

