-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-117-050912'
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

	if(select count(*) from sysobjects where xtype='FN' and lower(name)='DeixarSomenteNumeros')=0 
	begin

	exec('
	CREATE FUNCTION DeixarSomenteNumeros (@Texto varchar(200))  
	RETURNS varchar(200)
	
	 as
	
	BEGIN 
	declare @NovoTexto varchar(200)
	
	declare @indice int
	declare @cLetra varchar(1)
	
	set @NovoTexto=''''
	--set @Texto=''01.0001.111.0/14554a321310asdasd45454''
	set @indice =1
	
	while @indice <= len(@texto)
	begin
	
			
		set @cLetra= substring(@Texto,@indice,1)
		--print @cLetra
	
		if @cletra like ''[0-9]'' 
		begin
		   set @NovoTexto = @NovoTexto + @cLetra 
		end
		
		set @indice = @indice +1
	end
	--print @NovoTexto 
	return  @NovoTexto 
	
	END
	')

	end


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-110-140412'






