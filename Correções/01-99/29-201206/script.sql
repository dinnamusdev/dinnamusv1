

use principal
go

BEGIN TRAN
 
If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-201206' )  >0 
   begin	
      print '1.1-DTI-201206 JA FOI EXECUTADO NESTE BANCO'
       	
   end
 
else
begin
	    
   ----************************** ---
   ----    INICIO DO SCRIPT	  ---	
   ----************************** ---


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Atendimento') AND (syscolumns.name = 'Filial')
) =0
	alter table Atendimento add Filial smallint null
 






   ----************************** ---
   ----    FIM DO SCRIPT	  ---	
   ----************************** ---
  
    -- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
   If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-201206' )  =0 
       begin
          insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-201206' ,getdate(),'Fernando')
          Print 'Script 1.1-DTI-201206 EXECUTADO COM SUCESSO !!!!'
       end
end 

IF @@ERROR <> 0 
   ROLLBACK TRAN
ELSE
   COMMIT TRAN	
 










