
----CRIADO O PERFIL DE ACESSO PARA VENDER NO PDV
DECLARE @PKACESSO INT
declare @codusuario int, @loja varchar(2)
declare lista_usuario cursor for 
SELECT distinct codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario

open lista_usuario

fetch next from lista_usuario
into @codusuario,@loja

while @@fetch_status=0
begin
	

	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where
			codusuario=@codusuario and 
			nomeopcao='PDV_CNS' and 
			substring(nivel,1,charindex('.',nivel)-1)=@loja )=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'CONSULTA DE VENDAS EFETIVADAS',@loja +'.5.33.3','N','PDV_CNS')



	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario



if (select count(*) from modulosdisponiveis where  opcaomenu='PDV_CNS')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CONSULTA DE VENDAS EFETIVADAS','5.33.3','PDV_CNS')

 
 