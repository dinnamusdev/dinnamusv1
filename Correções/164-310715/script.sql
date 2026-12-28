-- script parte do pacote 164-310715

delete from forneceproduto
where chaveunica in (
select min(chaveunica) maisantigo from forneceproduto
group by codigo	
having count(*)>1
)