
DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO ='%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'

-------------------lojas

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ibs_aliquota_uf' and 
	lower(table_name)='lojas')=0 
begin	
	alter table lojas add ibs_aliquota_uf float null
end

exec('update lojas  set ibs_aliquota_uf= 0.1')

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ibs_aliquota_municipio' and 
	lower(table_name)='lojas')=0 
begin	
	alter table lojas add ibs_aliquota_municipio float null
end


exec('update lojas  set ibs_aliquota_municipio = 0.0')


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cbs_aliquota' and 
	lower(table_name)='lojas')=0 
begin	
	alter table lojas add cbs_aliquota float null
end

exec('update lojas  set cbs_aliquota = 0.9')


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='regime_trib_liberado' and 
	lower(table_name)='lojas')=0 
begin	
	alter table lojas add regime_trib_liberado varchar(10) null
end

exec('update lojas set regime_trib_liberado=''1,2,3''')


--------------- emitente avulso

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where  
	lower(table_name)='emitenteavulso')>0 
begin	
	 
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='ibs_aliquota_uf' and 
		lower(table_name)='emitenteavulso')=0 
	begin	
		alter table emitenteavulso add ibs_aliquota_uf float null
	end

	exec('update emitenteavulso  set ibs_aliquota_uf= 0.1')

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='ibs_aliquota_municipio' and 
		lower(table_name)='emitenteavulso')=0 
	begin	
		alter table emitenteavulso add ibs_aliquota_municipio float null
	end
	
	exec('update emitenteavulso  set ibs_aliquota_municipio= 0')
	
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='cbs_aliquota' and 
		lower(table_name)='emitenteavulso')=0 
	begin	
		alter table emitenteavulso add cbs_aliquota float null
	end

	update emitenteavulso  set cbs_aliquota= 0.9
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='regime_trib_liberado' and 
		lower(table_name)='emitenteavulso')=0 
	begin	
		alter table emitenteavulso add regime_trib_liberado varchar(10) null
		
	end
	exec('update emitenteavulso set regime_trib_liberado=''1,2,3''')
	
	



end

---------------------------cadproduto

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ibs_cbs_cst' and 
	lower(table_name)='cadproduto')=0 
begin	
	alter table cadproduto add ibs_cbs_cst varchar(10) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ibs_cbs_cclasstrib' and 
	lower(table_name)='cadproduto')=0 
begin	
	alter table cadproduto add ibs_cbs_cclasstrib varchar(10) null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 	 
	where lower(table_name)='cbs_ibs_cst')=0  
begin	

	exec('
	
	CREATE TABLE [cbs_ibs_cst] (
		[id] [int] NOT NULL ,
		[cst] [varchar] (10) COLLATE Latin1_General_CI_AS NOT NULL ,
		[descricao] [varchar] (500) COLLATE Latin1_General_CI_AS NOT NULL ,
		CONSTRAINT [PK_cbs_ibs_cst] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] 
	) ON [PRIMARY]
	')

end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 	 
	where lower(table_name)='cbs_ibs_cst_cclasstrib')=0 
begin	

	exec('
	CREATE TABLE [cbs_ibs_cst_cclasstrib] (
		[id] [int] NOT NULL ,
		[cst] [varchar] (10) COLLATE Latin1_General_CI_AS NOT NULL ,
		[cclasstrib] [varchar] (10) COLLATE Latin1_General_CI_AS NOT NULL ,
		[descricao] [varchar] (500) COLLATE Latin1_General_CI_AS NOT NULL ,
		CONSTRAINT [PK_cbs_ibs_cst_cclasstribt] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] 
	) ON [PRIMARY]
	
	')

end


delete from cbs_ibs_cst

INSERT INTO cbs_ibs_cst (id, cst, descricao) 
select 1, '000', 'Tributação integral' union 
select 2, '010', 'Tributação com alíquotas uniformes'union 
select 3, '011', 'Tributação com alíquotas uniformes reduzidas' union 
select 4, '200', 'Alíquota reduzida' union 
select 5, '220', 'Alíquota fixa' union 
select 6, '221', 'Alíquota fixa proporcional' union 
select 7, '222', 'Redução de Base de Cálculo' union 
select 8, '400', 'Isenção' union 
select 9, '410', 'Imunidade e não incidência' union 
select 10, '510', 'Diferimento' union 
select 11, '515', 'Diferimento com redução de alíquota' union 
select 12, '550', 'Suspensão' union 
select 13, '620', 'Tributação monofásica' union 
select 14, '800', 'Transferência de crédito' union 
select 15, '810', 'Ajuste de IBS na ZFM' union 
select 16, '811', 'Ajustes' union 
select 17, '820', 'Tributação em documento específico' union 
select 18, '830', 'Exclusão de base de cálculo'

delete cbs_ibs_cst_cclasstrib

INSERT INTO cbs_ibs_cst_cclasstrib (id, cst, cclasstrib, descricao)
SELECT 1, '000', '000001', 'Situações tributadas integralmente pelo IBS e CBS.' UNION ALL
SELECT 2, '000', '000002', 'Exploração de via' UNION ALL
SELECT 3, '000', '000003', 'Regime automotivo - projetos incentivados (art. 311)' UNION ALL
SELECT 4, '000', '000004', 'Regime automotivo - projetos incentivados (art. 312)' UNION ALL
SELECT 5, '010', '010001', 'Operações do FGTS não realizadas pela Caixa Econômica Federal' UNION ALL
SELECT 6, '010', '010002', 'Operações do serviço financeiro' UNION ALL
SELECT 7, '011', '011001', 'Planos de assistência funerária.' UNION ALL
SELECT 8, '011', '011002', 'Planos de assistência à saúde' UNION ALL
SELECT 9, '011', '011003', 'Intermediação de planos de assistência à saúde' UNION ALL
SELECT 10, '011', '011004', 'Concursos e prognósticos' UNION ALL
SELECT 11, '011', '011005', 'Planos de assistência à saúde de animais domésticos' UNION ALL
SELECT 12, '200', '200001', 'Serviços de transporte de bens até as zonas de processamento de exportação e bens exportados a partir das zonas de processamento de exportação' UNION ALL
SELECT 13, '200', '200002', 'Fornecimento ou importação para produtor rural não contribuinte ou TAC' UNION ALL
SELECT 14, '200', '200003', 'Vendas de produtos destinados à alimentação humana (Anexo I)' UNION ALL
SELECT 15, '200', '200004', 'Fornecimento de dispositivos médicos (Anexo XII)' UNION ALL
SELECT 16, '200', '200005', 'Fornecimento de dispositivos médicos para órgãos da administração pública e entidades de saúde imunes (Anexo IV)' UNION ALL
SELECT 17, '200', '200006', 'Situação de emergência de saúde pública reconhecida pelo Poder público (Anexo XII)' UNION ALL
SELECT 18, '200', '200007', 'Fornecimento dos dispositivos de acessibilidade próprios para pessoas com deficiência (Anexo XIII)' UNION ALL
SELECT 19, '200', '200008', 'Fornecimento dos dispositivos de acessibilidade próprios para pessoas com deficiência adquiridos por órgãos da administração pública (Anexo V)' UNION ALL
SELECT 20, '200', '200009', 'Fornecimento dos medicamentos registrados na Anvisa' UNION ALL
SELECT 21, '200', '200010', 'Fornecimento dos medicamentos registrados na Anvisa, adquiridos por órgãos da administração pública' UNION ALL
SELECT 22, '200', '200011', 'Fornecimento das composições para nutrição enteral e parenteral quando adquiridas por órgãos da administração pública (Anexo VI)' UNION ALL
SELECT 23, '200', '200012', 'Situação de emergência de saúde pública reconhecida pelo Poder público' UNION ALL
SELECT 24, '200', '200013', 'Fornecimento de tampões higiênicos, absorventes higiênicos internos ou externos' UNION ALL
SELECT 25, '200', '200014', 'Fornecimento dos produtos hortícolas, frutas e ovos (Anexo XV)' UNION ALL
SELECT 26, '200', '200015', 'Venda de automóveis de passageiros de fabricação nacional adquiridos por motoristas profissionais ou pessoas com deficiência' UNION ALL
SELECT 27, '200', '200016', 'Prestação de serviços de pesquisa e desenvolvimento por Instituição Científica, Tecnológica e de Inovação (ICT)' UNION ALL
SELECT 28, '200', '200017', 'Operações relacionadas ao FGTS' UNION ALL
SELECT 29, '200', '200018', 'Operações de resseguro e retrocessão' UNION ALL
SELECT 30, '200', '200019', 'Importador dos serviços financeiros contribuinte' UNION ALL
SELECT 31, '200', '200020', 'Operação praticada por sociedades cooperativas optantes por regime específico do IBS e CBS' UNION ALL
SELECT 32, '200', '200021', 'Serviços de transporte público coletivo de passageiros ferroviário e hidroviário' UNION ALL
SELECT 33, '200', '200022', 'Operação originada fora da ZFM que destine bem material industrializado a contribuinte estabelecido na ZFM' UNION ALL
SELECT 34, '200', '200023', 'Operação realizada por indústria incentivada que destine bem material intermediário para outra indústria incentivada na ZFM' UNION ALL
SELECT 35, '200', '200024', 'Operação originada fora das Áreas de Livre Comércio destinadas a contribuinte estabelecido nas Áreas de Livre Comércio' UNION ALL
SELECT 36, '200', '200025', 'Fornecimento dos serviços de educação relacionados ao Programa Universidade para Todos (Prouni)' UNION ALL
SELECT 37, '200', '200026', 'Locação de imóveis localizados nas zonas reabilitadas' UNION ALL
SELECT 38, '200', '200027', 'Operações de locação, cessão onerosa e arrendamento de bens imóveis' UNION ALL
SELECT 39, '200', '200028', 'Fornecimento dos serviços de educação (Anexo II)' UNION ALL
SELECT 40, '200', '200029', 'Fornecimento dos serviços de saúde humana (Anexo III)' UNION ALL
SELECT 41, '200', '200030', 'Venda dos dispositivos médicos (Anexo IV)' UNION ALL
SELECT 42, '200', '200031', 'Fornecimento dos dispositivos de acessibilidade próprios para pessoas com deficiência (Anexo V)' UNION ALL
SELECT 43, '200', '200032', 'Fornecimento dos medicamentos registrados na Anvisa ou produzidos por farmácias de manipulação, ressalvados os medicamentos sujeitos à alíquota zero' UNION ALL
SELECT 44, '200', '200033', 'Fornecimento das composições para nutrição enteral e parenteral (Anexo VI)' UNION ALL
SELECT 45, '200', '200034', 'Fornecimento dos alimentos destinados ao consumo humano (Anexo VII)' UNION ALL
SELECT 46, '200', '200035', 'Fornecimento dos produtos de higiene pessoal e limpeza (Anexo VIII)' UNION ALL
SELECT 47, '200', '200036', 'Fornecimento de produtos agropecuários, aquícolas, pesqueiros, florestais e extrativistas vegetais in natura' UNION ALL
SELECT 48, '200', '200037', 'Fornecimento de serviços ambientais de conservação ou recuperação da vegetação nativa' UNION ALL
SELECT 49, '200', '200038', 'Fornecimento dos insumos agropecuários e aquícolas (Anexo IX)' UNION ALL
SELECT 50, '200', '200039', 'Fornecimento dos bens e serviços relacionados com produções nacionais artísticas, culturais, de eventos, jornalísticas e audiovisuais (Anexo X)' UNION ALL
SELECT 51, '200', '200040', 'Fornecimento de serviços de comunicação institucional à administração pública' UNION ALL
SELECT 52, '200', '200041', 'Fornecimento de serviço de educação desportiva (art. 141. I)' UNION ALL
SELECT 53, '200', '200042', 'Fornecimento de serviço de gestão e exploração do desporto (art. 141. II)' UNION ALL
SELECT 54, '200', '200043', 'Fornecimento à administração pública dos serviços e dos bens relativos à soberania (Anexo XI)' UNION ALL
SELECT 55, '200', '200044', 'Operações e prestações de serviços de segurança da informação e segurança cibernética desenvolvidos por sociedade que tenha sócio brasileiro (Anexo XI)' UNION ALL
SELECT 56, '200', '200045', 'Operações relacionadas a projetos de reabilitação urbana de zonas históricas e de áreas críticas de recuperação e reconversão urbanística' UNION ALL
SELECT 57, '200', '200046', 'Operações com bens imóveis' UNION ALL
SELECT 58, '200', '200047', 'Bares e Restaurantes' UNION ALL
SELECT 59, '200', '200048', 'Hotelaria, Parques de Diversão e Parques Temáticos' UNION ALL
SELECT 60, '200', '200049', 'Transporte coletivo de passageiros rodoviário, ferroviário e hidroviário' UNION ALL
SELECT 61, '200', '200050', 'Serviços de transporte aéreo regional coletivo de passageiros ou de carga' UNION ALL
SELECT 62, '200', '200051', 'Agências de Turismo' UNION ALL
SELECT 63, '200', '200052', 'Prestação de serviços de profissões intelectuais' UNION ALL
SELECT 64, '200', '200053', 'Fornecimento de medicamentos registrados na Anvisa, quando  classificados como soros ou vacinas' UNION ALL
SELECT 65, '220', '220001', 'Incorporação imobiliária submetida ao regime especial de tributação' UNION ALL
SELECT 66, '220', '220002', 'Incorporação imobiliária submetida ao regime especial de tributação' UNION ALL
SELECT 67, '220', '220003', 'Alienação de imóvel decorrente de parcelamento do solo' UNION ALL
SELECT 68, '221', '221001', 'Locação, cessão onerosa ou arrendamento de bem imóvel com alíquota sobre a receita bruta' UNION ALL
SELECT 69, '222', '222001', 'Transporte internacional de passageiros, caso os trechos de ida e volta sejam vendidos em conjunto' UNION ALL
SELECT 70, '400', '400001', 'Fornecimento de serviços de transporte público coletivo de passageiros rodoviário e metroviário' UNION ALL
SELECT 71, '400', '400002', 'Fornecimento de serviços de transporte público coletivo de passageiros rodoviário e metroviário com medição por quilômetro rodado' UNION ALL
SELECT 72, '410', '410001', 'Fornecimento de bonificações quando constem no documento fiscal e que não dependam de evento posterior' UNION ALL
SELECT 73, '410', '410002', 'Transferências entre estabelecimentos pertencentes ao mesmo contribuinte' UNION ALL
SELECT 74, '410', '410003', 'Doações sem contraprestação em benefício do doador' UNION ALL
SELECT 75, '410', '410004', 'Exportações de bens e serviços' UNION ALL
SELECT 76, '410', '410005', 'Fornecimentos realizados pela União, pelos Estados, pelo Distrito Federal e pelos Municípios' UNION ALL
SELECT 77, '410', '410006', 'Fornecimentos realizados por entidades religiosas e templos de qualquer culto' UNION ALL
SELECT 78, '410', '410007', 'Fornecimentos realizados por partidos políticos, entidades sindicais e instituições de educação e de assistência social' UNION ALL
SELECT 79, '410', '410008', 'Fornecimentos de livros, jornais, periódicos e do papel destinado a sua impressão' UNION ALL
SELECT 80, '410', '410009', 'Fornecimentos de fonogramas e videofonogramas musicais produzidos no Brasil' UNION ALL
SELECT 81, '410', '410010', 'Fornecimentos de serviço de comunicação nas modalidades de radiodifusão sonora e de sons e imagens de recepção livre e gratuita' UNION ALL
SELECT 82, '410', '410011', 'Fornecimentos de ouro, quando definido em lei como ativo financeiro ou instrumento cambial' UNION ALL
SELECT 83, '410', '410012', 'Fornecimento de condomínio edilício não optante pelo regime regular' UNION ALL
SELECT 84, '410', '410013', 'Exportações de combustíveis' UNION ALL
SELECT 85, '410', '410014', 'Fornecimento de produtor rural não contribuinte' UNION ALL
SELECT 86, '410', '410015', 'Fornecimento por transportador autônomo não contribuinte' UNION ALL
SELECT 87, '410', '410016', 'Fornecimento ou aquisição de resíduos sólidos' UNION ALL
SELECT 88, '410', '410017', 'Aquisição de bem móvel com crédito presumido sob condição de revenda realizada' UNION ALL
SELECT 89, '410', '410018', 'Operações relacionadas aos fundos garantidores e executores de políticas públicas' UNION ALL
SELECT 90, '410', '410019', 'Exclusão da gorjeta na base de cálculo no fornecimento de alimentação' UNION ALL
SELECT 91, '410', '410020', 'Exclusão do valor de intermediação na base de cálculo no fornecimento de alimentação' UNION ALL
SELECT 92, '410', '410021', 'Contribuição de que trata o art. 149-A da Constituição Federal' UNION ALL
SELECT 93, '410', '410022', 'Consolidação da propriedade do bem pelo credor' UNION ALL
SELECT 94, '410', '410023', 'Alienação de bens móveis ou imóveis que tenham sido objeto de garantia em que o prestador da garantia não seja contribuinte' UNION ALL
SELECT 95, '410', '410024', 'Consolidação da propriedade do bem pelo grupo de consórcio' UNION ALL
SELECT 96, '410', '410025', 'Alienação de bem que tenha sido objeto de garantia em que o prestador da garantia não seja contribuinte' UNION ALL
SELECT 97, '410', '410026', 'Doação com anulação de crédito' UNION ALL
SELECT 98, '410', '410027', 'Exportação de serviço ou de bem imaterial' UNION ALL
SELECT 99, '410', '410028', 'Operações com bens imóveis realizadas por pessoas físicas não consideradas contribuintes' UNION ALL
SELECT 100, '410', '410029', 'Operações acobertadas somente pelo ICMS' UNION ALL
SELECT 101, '410', '410030', 'Estorno de crédito por perecimento, deteriorização, roubo, furto ou extravio.' UNION ALL
SELECT 102, '410', '410031', 'Fornecimento em período anterior ao início de vigência de incidências de CBS e IBS' UNION ALL
SELECT 103, '410', '410032', 'Tributos incidentes na operação que não integram a base de cálculo do IBS e da CBS' UNION ALL
SELECT 104, '410', '410033', 'Operações de Fundos de Investimento Imobiliário (FII) e Fundos de Investimento nas Cadeias Produtivas do Agronegócio (Fiagro)' UNION ALL
SELECT 105, '410', '410034', 'Operações de fundos de investimento' UNION ALL
SELECT 106, '410', '410035', 'Fornecimento realizado por nanoempreendedor' UNION ALL
SELECT 107, '410', '410999', 'Operações não onerosas sem previsão de tributação, não especificadas anteriormente' UNION ALL
SELECT 108, '510', '510001', 'Operações, sujeitas a diferimento, com energia elétrica, relativas à importação, geração, comercialização, distribuição e transmissão' UNION ALL
SELECT 109, '515', '515001', 'Operações, sujeitas a diferimento, com insumos agropecuários e aquícolas (Anexo IX)' UNION ALL
SELECT 110, '550', '550001', 'Exportações de bens materiais' UNION ALL
SELECT 111, '550', '550002', 'Regime de Trânsito' UNION ALL
SELECT 112, '550', '550003', 'Regimes de Depósito (art. 85)' UNION ALL
SELECT 113, '550', '550004', 'Regimes de Depósito (art. 87)' UNION ALL
SELECT 114, '550', '550005', 'Regimes de Depósito (art. 87, Parágrafo único)' UNION ALL
SELECT 115, '550', '550006', 'Regimes de Permanência Temporária' UNION ALL
SELECT 116, '550', '550007', 'Regimes de Aperfeiçoamento' UNION ALL
SELECT 117, '550', '550008', 'Importação de bens para o Regime de Repetro-Temporário' UNION ALL
SELECT 118, '550', '550009', 'GNL-Temporário' UNION ALL
SELECT 119, '550', '550010', 'Repetro-Permanente' UNION ALL
SELECT 120, '550', '550011', 'Repetro-Industrialização' UNION ALL
SELECT 121, '550', '550012', 'Repetro-Nacional' UNION ALL
SELECT 122, '550', '550013', 'Repetro-Entreposto' UNION ALL
SELECT 123, '550', '550014', 'Zona de Processamento de Exportação' UNION ALL
SELECT 124, '550', '550015', 'Regime Tributário para Incentivo à Modernização e à Ampliação da Estrutura Portuária' UNION ALL
SELECT 125, '550', '550016', 'Regime Especial de Incentivos para o Desenvolvimento da Infraestrutura' UNION ALL
SELECT 126, '550', '550017', 'Regime Tributário para Incentivo à Atividade Econômica Naval' UNION ALL
SELECT 127, '550', '550018', 'Desoneração da aquisição de bens de capital' UNION ALL
SELECT 128, '550', '550019', 'Importação de bem material por indústria incentivada para utilização na ZFM' UNION ALL
SELECT 129, '550', '550020', 'Áreas de livre comércio' UNION ALL
SELECT 130, '550', '550021', 'Industrialização destinada a exportações' UNION ALL
SELECT 131, '550', '550022', 'Regime Especial de Incentivos para a Produção de Hidrogênio de Baixa Emissão de Carbono (Rehidro)' UNION ALL
SELECT 132, '550', '550023', 'Operações com hidrocarbonetos líquidos derivados de petróleo não combustíveis ou de gás natural, inclusive nafta' UNION ALL
SELECT 133, '620', '620001', 'Tributação monofásica sobre combustíveis' UNION ALL
SELECT 134, '620', '620002', 'Tributação monofásica com responsabilidade pela retenção sobre combustíveis' UNION ALL
SELECT 135, '620', '620003', 'Tributação monofásica com tributos retidos por responsabilidade sobre combustíveis' UNION ALL
SELECT 136, '620', '620004', 'Tributação monofásica sobre mistura de EAC com gasolina A em percentual superior ao obrigatório' UNION ALL
SELECT 137, '620', '620005', 'Tributação monofásica sobre mistura de EAC com gasolina A em percentual inferior ao obrigatório' UNION ALL
SELECT 138, '620', '620006', 'Tributação monofásica sobre combustíveis cobrada anteriormente' UNION ALL
SELECT 139, '800', '800001', 'Fusão, cisão ou incorporação' UNION ALL
SELECT 140, '800', '800002', 'Transferência de crédito do associado, inclusive as cooperativas singulares' UNION ALL
SELECT 141, '810', '810001', 'Crédito presumido de IBS sobre o valor apurado nos fornecimentos a partir da ZFM' UNION ALL
SELECT 142, '811', '811001', 'Anulação de Crédito por Saídas Imunes/Isentas' UNION ALL
SELECT 143, '811', '811002', 'Débitos de notas fiscais não processadas na apuração' UNION ALL
SELECT 144, '811', '811003', 'Desenquadramento do Simples Nacional' UNION ALL
SELECT 145, '820', '820001', 'Documento com informações de fornecimento de serviços de planos de assistência à saúde' UNION ALL
SELECT 146, '820', '820002', 'Documento com informações de fornecimento de serviços de planos de assistência funerária' UNION ALL
SELECT 147, '820', '820003', 'Documento com informações de fornecimento de serviços de planos de assistência à saúde de animais domésticos' UNION ALL
SELECT 148, '820', '820004', 'Documento com informações de prestação de serviços de consursos de prognósticos' UNION ALL
SELECT 149, '820', '820005', 'Documento com informações de alienação de bens imóveis' UNION ALL
SELECT 150, '820', '820006', 'Documento com informações de fornecimento de serviços de exploração de via' UNION ALL
SELECT 151, '820', '820007', 'Documento com informações de fornecimento de serviços financeiros' UNION ALL
SELECT 152, '820', '820008', 'Documento com informações de fornecimento, mas com tributação realizada em fatura anterior' UNION ALL
SELECT 153, '820', '820009', 'Cobrança relativa a fornecimentos declarados em outro documento' UNION ALL
SELECT 154, '830', '830001', 'Documento com exclusão da BC da CBS e do IBS de energia elétrica fornecida pela distribuidora à UC';


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 	 
	where lower(table_name)='cst_de_para')=0 
begin
	exec('
	CREATE TABLE [cst_de_para] (
		[id] [int] NOT NULL ,
		[loja] [int] NULL ,
		[cst_origem] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[cst_destino] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[regime_destino] [int] NULL ,
		[ultimamodificacao] [datetime] NULL ,
		CONSTRAINT [PK_cst_de_para] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] 
	) ON [PRIMARY]
	')
end


exec('update cadproduto set ibs_cbs_cst=''000'', ibs_cbs_cclasstrib=''000001''') 
