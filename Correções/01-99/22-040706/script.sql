
BEGIN TRANSACTION

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-180706.1'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
 

ALTER TABLE PAGTOORC ADD OBJETOCAIXA INT NULL
 
alter table pagtoorc add CODCAIXA  INT NULL
 
alter table pagtoorc add ControleCx varchar(20) null
 
alter table pagtoorc add  Condicional_Marcado_Exclusao bit null
 
alter table dadosorc add VendaCondicional bit null
 
alter table itensorc add comissao money null
 
alter table itensorc add Condicional_Marcado_Exclusao bit null

 
 

COMMIT TRAN


--delete from blv_dti where idScriptAtualizacao ='1.1-DTI-180706'