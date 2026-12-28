-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-119-021012'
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

	
	/*

	  ALTERAR VIA ENTERPRISE A TIPAGEM DOS SEGUINTE CAMPOS . E SOMENTE DEPOIS RODAR ESSE SCRIPT
	  ---------------------------------------------------------------
	  CAMPO	   	   	CAMPO		TIPO ATUAL	NOVO TIPO	
	  ---------------------------------------------------------------
	  DADOSORC 	   	CODIGO		INT	   	BIGINT
	  ITENSORC		IDUNICO		INT		BIGINT
	  PARCORC		IDUNICO 	INT		BIGINT
	  PAGTOORC		IDUNICO 	INT		BIGINT
	  ITENSDEVOLVIDOS	IDUNICO 	INT		BIGINT
	  
	  ARECEBER		CODIGO  	INT		BIGINT
	  BAIXAREC		CHAVEUNICA 	INT 

	  CHEQUES		chaveid		INT		BIGINT
	  MOVISITUCH		chaveunica	INT		BIGINT
	  CHEQUESORCAMENTO	chaveid		INT		BIGINT
		
	  VENDASCARTAO		IDUNICO		INT		BIGINT
	  PARCVENDACARTAO	CodigoId	INT 		BIGINT

	  CAIXA		   	CODIGO		INT		BIGINT
	  ABRIRCAIXA  	   	CODIGO		INT		BIGINT
	  SALDOCAIXA	   	CODIGO		INT		BIGINT
	
	  DADOSMOVIESTOQUE	CODIGO		INT		BIGINT
	  ITENSMOVESTOQUE	chaveunica	INT		BIGINT	   
	*/	

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-110-140412'






--select * from syscolumns