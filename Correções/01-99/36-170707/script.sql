
use principal
go



declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-170707'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
 
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	alter table itensorc add DescontoLiberado money null
	alter table ITENSDEVOLVIDOS add DescontoLiberado money null

	ALTER TABLE lojas ADD SequenciaBusca  varchar(200) null
	
	update lojas set SequenciaBusca=upper('ig.codbarraint;ig.codbarraforn;ig.referencia;cp.codigo;igbe.codigo')

	alter table lojas add Balanca_InicioCodigo int null
	alter table lojas add Balanca_TamanhoCodigo int null
	alter table Lojas add Balanca_InicioPeso int null
	alter table Lojas add Balanca_TamanhoPeso int null
 
	update lojas set Balanca_InicioCodigo=2,Balanca_TamanhoCodigo=6,Balanca_InicioPeso=8,Balanca_TamanhoPeso =5
	
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   --insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'


end





--delete from blv_dti where idScriptAtualizacao ='1.1-DTI-180706'


