----CRIADO O PERFIL DE ACESSO PARA VENDER NO PDV
DECLARE @PKACESSO INT
declare @codusuario int, @loja varchar(2)
declare lista_usuario cursor for 
SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario

open lista_usuario

fetch next from lista_usuario
into @codusuario,@loja

while @@fetch_status=0
begin
	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='LIMITE_CP')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'Editar limite do crediario',@loja +'.1.20','N','LIMITE_CP')

	

	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario



if (select count(*) from modulosdisponiveis where  opcaomenu='LIMITE_CP')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Editar limite do crediario','1.20','LIMITE_CP')
