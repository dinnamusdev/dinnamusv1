

use principal
go

BEGIN TRAN
 
If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-220906' )  >0 
   begin	
      print '1.1-DTI-220906 JA FOI EXECUTADO NESTE BANCO'
       	
   end
 
else
begin
	    
   ----************************** ---
   ----    INICIO DO SCRIPT	  ---	
   ----************************** ---
   alter table itensorc add EstoqueOK bit null

   ----************************** ---
   ----    FIM DO SCRIPT	  ---	
   ----************************** ---
  
    -- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
   If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-220906' )  =0 
       begin
          insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-220906' ,getdate(),'Fernando')
          Print 'Script 1.1-DTI-060806 EXECUTADO COM SUCESSO !!!!'
       end
end 

IF @@ERROR <> 0 
   ROLLBACK TRAN
ELSE
   COMMIT TRAN	
 










