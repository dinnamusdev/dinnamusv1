

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-261007.2'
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

	update itensorc set seq=null
	
	declare @codigo bigint,@qtreg int
	declare @seq bigint

	declare lista cursor for
	select io.codigo, isnull(count(io.idunico),0) qtreg
		from itensorc io
		group by io.codigo
	
	open lista 
	fetch next from lista
	into @codigo,@qtreg
	
	while @@fetch_status=0
	begin	
		set @seq=1
		while @seq<=@qtreg					
		begin
			update itensorc set seq=@seq where idunico in
			(
			select min(idunico) from itensorc where codigo=@codigo and seq is null 
			)
			set @seq=@seq+1
		end
		

		fetch next from lista
		into @codigo,@qtreg

	end
	close lista
	deallocate lista

	
	

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end









