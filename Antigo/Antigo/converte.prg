use tabela
zap
nHand := fopen("vitrine.txt")
cLinha:=""
cLetra:=" "
while .t.
      nREt := fread(nHand,@cLetra,1)
      if cLetra=chr(10) .or. cLetra = chr(13)
        ?cLinha
        if len(cLinha)> 0 
           GravaLinha(cLinha)
        endif
        cLetra:=" "

        cLinha:=""
     else
        cLinha+=cLetra
     endif
endd
fclose(nHand)

Func GravaLinha(cLinha)
    sele tabela   
    appe blan
    tabela->codigo :=val(substr(cLinha,1,4))
    tabela->descricao := substr(cLinha,6,40)
    tabela->codcor := val(substr(cLinha,92,3))
    tabela->cor := substr(cLinha,56,12)
    tabela->tam := substr(cLinha,76,7)
    tabela->codbarra := substr(cLinha,86,13)

    nPosVirgula := at("," , trim( substr(cLinha,101,13)) )
    nDecimal := val(substr(substr(cLinha,101,13),nPosVirgula+1,2))/100
    

    tabela->preco := val(trim( substr(cLinha,101,13)))+ nDecimal
    




    
