-- SCRIPT PARTE DA ATUALIZAÇÃO '1.1-DTI-153-170315'

if(select count(*) from sysobjects where name='GerarNovoSequencialTabelaPDV')=0
begin
exec('
create Procedure GerarNovoSequencialTabelaPDV(@cNomeTabela varchar(100), @Data datetime, @nValor bigint output, @nIndiceSequenciamento bigint output)

as

 
SET NOCOUNT On

 

set @nValor=0


if (select count(*) from lojas  where isnull(TipoResetSequencialVenda,0)=1)>0 
   begin
	
	   if (select count(*) from Sequencial (updlock) where Data=@Data and NomeTabela=@cNomeTabela)=0
		begin
   		    set @nValor=1	
		    --select @nIndiceSequenciamento=1	
   	            insert into Sequencial(NomeTabela,Data,Valor) values (@cNomeTabela,@Data,@nValor)	

		end
	   else
		begin
		    select @nValor=Valor from Sequencial (updlock) where data=@Data and NomeTabela=@cNomeTabela
		    set @nValor=@nValor+1
		    update sequencial set valor=@nValor where data=@Data and NomeTabela=@cNomeTabela
 		end

          select @nIndiceSequenciamento = datediff (day,min(data),@Data)+1 from sequencial
   end
else
   begin
	   if (select count(*) from  Sequencial (updlock) where NomeTabela=@cNomeTabela) =0
		begin	
			set @nValor=1
			insert into Sequencial(NomeTabela,Valor) values (@cNomeTabela,1)
			set @nIndiceSequenciamento=IDENT_CURRENT(''Sequencial'')
		end	 
	   else
		begin
		     select @nValor=Valor,@nIndiceSequenciamento=IndiceSequenciamento from Sequencial (updlock)
		     set @nValor= @nValor+1   	
	     	     update sequencial set valor=@nValor where NomeTabela=@cNomeTabela
		end		
   end

SET NOCOUNT Off
 ')
END

