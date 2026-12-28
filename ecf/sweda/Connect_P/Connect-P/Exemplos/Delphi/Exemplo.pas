{
 Módulo: Exemplo.pas

 Sweda Connect/P
 Versão 1.00, agosto 2005
 Sweda Informática Ltda.
}

unit Exemplo;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ConnectP, Buttons, ComCtrls, Gauges;

// O diretório da DLL poderá ser alterado. Veja topo do arquivo connect.pas


// Classe FormExemplo
type

  TFormExemplo = class(TForm)
    EmitirCF: TButton;
    Parametros: TBitBtn;
    EmitirCNF: TButton;
    Info: TBitBtn;
    InfoECF: TRichEdit;
    StatusECF: TStatusBar;
    CapturaOnLine: TBitBtn;
    LeiturasFiscais: TButton;
    Relatorio: TButton;
    EstornoPagamento: TBitBtn;
    GroupBox1: TGroupBox;
    TEFReimpressao: TBitBtn;
    TEFEstorno: TBitBtn;
    TEF2Via: TButton;
    MemoriaFiscal: TButton;
    DetectarECF: TButton;
    CapturaMFD: TButton;
    ArquivoSintegera: TButton;
    ArquivoOrigem: TOpenDialog;
    ArquivoDestino: TSaveDialog;
    procedure EmitirCFClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure EmitirCNFClick(Sender: TObject);
    procedure InfoClick(Sender: TObject);
    procedure ParametrosClick(Sender: TObject);
    procedure CapturaOnLineClick(Sender: TObject);
    procedure LeiturasFiscaisClick(Sender: TObject);
    procedure RelatorioClick(Sender: TObject);
    procedure EstornoPagamentoClick(Sender: TObject);
    procedure TEFReimpressaoClick(Sender: TObject);
    procedure TEF2ViaClick(Sender: TObject);
    procedure TEFEstornoClick(Sender: TObject);
    procedure MemoriaFiscalClick(Sender: TObject);
    procedure DetectarECFClick(Sender: TObject);
    procedure CapturaMFDClick(Sender: TObject);
    procedure ArquivoSintegeraClick(Sender: TObject);
  private
    { Private declarations }
  public
    procedure EmitirComprovantesTEF();
    function ECFVendaOk() : Boolean;
    { Public declarations }
  end;

// Rotina de tratamento dos eventos comunicados pelo ECF...
  procedure EventoMensagemECF (ECF : PTECFSweda; Texto: PChar; Extensao : Word); stdcall;


var

  FormExemplo: TFormExemplo;

/////////////////////////////////////////////////////////////////////////////////////////
// Memória compartilhada...
ECF : TECFSweda;


/////////////////////////////////////////////////////////////////////////////////////////
// parâmetros de configuração do ECF

const
// Registro de configuração, definida pela aplicação
  ParametrosECF : TParametros =
  (
// Dados de identificação do usuário
     CNPJ: '53.485.215/0001-06';
     IE: '111.072.115.110';
     IM: '';
     SimboloMoeda: 'R$';
     Centavos: true;
     Cliche:            // (TCliche)
     (  RazaoSocial: '<c><ld>SWEDA</ld>';
        NomeFantasia: '';
        Endereco: '<b>Rua Dona Brígida;713'#10'Vila Mariana São Paulo</b>'#10
     );

// Alíquotas de ICMS (TListaAliquotas)
     T:
     (  Itens: 5;
        Item:
         ('T05,00%',
          'T07,00%',
          'T10,00%',
          'T12,00%',
          'T17,00%', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''
       )
     );

// Alíquotas de ISSQN  (TListaAliquotas)
     S:
     (  Itens: 3;
        Item:
         ('S01,00%',
          'S10,00%',
          'S15,00%', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''
         )
     );

// Meios de pagamento (TListaMP)
     MP:
     (  Itens: 7;
        Item: (
         (  Classificacao: 1; Denominacao: 'Dinheiro' ),
         (  Classificacao: 2; Denominacao: 'C. Débito' ),
         (  Classificacao: 2; Denominacao: 'C. Crédito' ),
         (  Classificacao: 4; Denominacao: 'Cheque' ),
         (  Classificacao: 3; Denominacao: 'Ticket' ),
         (  Classificacao: 0; Denominacao: 'Outro' ),
         (  Classificacao: 0; Denominacao: 'Contra-Vale' ),
         (), (), (), (), (), (), (), (), (), (), (), (), (), ()
        )
     );

// Operações não fiscais (TListaONF)
     ONF:
     (  Itens: 5;
        Item: (
         (  Sinal: '-'; Denominacao: 'Sangria' ),
         (  Sinal: '-'; Denominacao: 'Numerário' ),
         (  Sinal: '+'; Denominacao: 'Boletos' ),
         (  Sinal: '+'; Denominacao: 'Carnês' ),
         (  Sinal: '-'; Denominacao: 'Consumo' ), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), ()
        )
     );

// Relatórios Gerenciais (TListaRG)
     RG:
     (  Itens: 6;
        Item: (
         (  Titulo: 'Fechamento' ),
         (  Titulo: 'Resumo Vendas' ),
         (  Titulo: 'Devolução' ),
         (  Titulo: 'Trocas' ),
         (  Titulo: 'Saida Op.' ),
         (  Titulo: 'Entrada Op.' ), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), (), ()
        )
     );

// Totalizadores não-tributados habilitados
     nF:  1; nI: 1;  nN: 1;
     nFS: 1; nIS: 1; nNS: 1;

// Outros
     Loja: 'SWE';
     Caixa: '001';
     CasaDecimalAdicional: true;
     DescontoISSQNHabilitado: true;
     Moeda: (  'REAL', 'REAIS'  );
     LogotipoUsuario: (  Arquivo: 'SWEDA.BMP'; Imagem: ()  );
     LogotipoAutenticacao : (  Arquivo: 'LOGOAUT.BMP'; Texto: ''  );
     Cheque :
     ( Favorecido: 'SWEDA INFORMÁTICA';
       Municipio: 'SÃO PAULO'
     );
 );

implementation

uses UnitOpcoesSintegra;

{$R *.dfm}


/////////////////////////////////////////////////////////////////////////////////////////
// Criação da interface e conexão com o ECF

procedure TFormExemplo.FormCreate(Sender: TObject);
begin
// Inicialização da DLL
   Caption := 'Sweda Connect - Versão: ' +
       IntToStr (SWEDA_VersaoInterface div 100) + '.' + IntToStr (SWEDA_VersaoInterface mod 100);
   Show();
   Update();


// Conexão com o ECF
   SWEDA_ConectarECF();

   if Boolean (ECF.ECF.Defeito.Codigo) then
       Application.MessageBox (ECF.ECF.Defeito.Descricao, 'AVISO!', MB_OK);
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Rotina de tratamento dos eventos comunicados pelo ECF...

procedure EventoMensagemECF (ECF : PTECFSweda; Texto: PChar; Extensao : Word); stdcall;
  const EstadosECF : array [0..4] of PChar =
  (  'Caixa Aberto!',
     'Dia Encerrado!',
     'Encerra o dia!',
     'Modo Técnico!',
     'Inativo'
  );
begin

   case ECF.Mensagem.Codigo of

      228: // Inicio da transmissão de textos...
           FormExemplo.InfoECF.Lines.Add (#10#10#10#10);

      401: // Recebito texto de leitura via comunicação serial...
           begin
              FormExemplo.InfoECF.Text := FormExemplo.InfoECF.Text + ECF.Mensagem.Dados;
              Exit;
           end;
   end;


// Atualiza as mensagens da barra de status...
   FormExemplo.StatusECF.Panels[0].Text := EstadosECF [ECF.Modo];
   FormExemplo.StatusECF.Panels[1].Text := ECF.Documento.Descricao;
   if (Boolean (ECF.Mensagem.Descricao[0]))
   then FormExemplo.StatusECF.Panels[2].Text := ECF.Mensagem.Descricao
   else FormExemplo.StatusECF.Panels[2].Text := ECF.Tarefa.Descricao;
   FormExemplo.StatusECF.Update;

// Configura os botões que comandam a emissão dos comprovantes do TEF (2ª, reimpressão e estorno)
   FormExemplo.TEF2Via.Enabled := (ECF.Documento.Codigo = 0) and (ECF.TEF.Emitido.Via = 1);
   FormExemplo.TEFReimpressao.Enabled := (ECF.Documento.Codigo = 0) and (ECF.TEF.Emitido.Via <> 0) And (ECF.TEF.Emitido.Reimpresso = False);
   FormExemplo.TEFEstorno.Enabled := (ECF.Documento.Codigo = 0) and ((ECF.TEF.Emitido.Estado = 2) Or (ECF.TEF.Emitido.Estado = 3));
end;



/////////////////////////////////////////////////////////////////////////////////////////
// Configuração de parâmetros

procedure TFormExemplo.ParametrosClick(Sender: TObject);
begin
// Gera um arquivo de configurações...
   SWEDA_GravarArquivoConfiguracao (@ParametrosECF);

// Quando em MIT, programa, se necessário o número sequencial
   if (ECF.Modo = 3) And Boolean (ECF.SemCaixa) then
      SWEDA_ProgramarParametrosCabecalhoRodape ('0001', '001');

// Verifica as a configuração do ECF
   if (SWEDA_ProgramarParametrosECF (@ParametrosECF, opRedefinirParametrosECF or opEmitirListagemParametros) = true)
      then Application.MessageBox ('Programação Ok!', 'Interface Sweda Connect', MB_OK);
end;

/////////////////////////////////////////////////////////////////////////////////////////
// Emissão do Comprovante de Crédito ou Débito

procedure TFormExemplo.EmitirComprovantesTEF();
begin

// Enquanto houver comprovantes ou parcelas não emitidas...
     while Boolean (ECF.TEF.NaoEmitidos) or (ECF.TEF.Emitido.Parcela < ECF.TEF.Emitido.Parcelas) do
// a. Abre o comprovante...
        if (SWEDA_AbrirCCD (ECF.TEF.NaoEmitido.MP.Indice, ECF.TEF.NaoEmitido.Valor, 1) = 0) then
        begin
// b. Imprime texto salvo em arquivo...
           SWEDA_ImprimirArquivoTexto ('CDC.TXT');
   // ou   SWEDA_ImprimirTextoNaoFiscal('string de texto...');
// c. Fecha...
           SWEDA_FecharDocumento ();
        end;
end;

/////////////////////////////////////////////////////////////////////////////////////////
// Preparação o ECF para operação de venda
function TFormExemplo.ECFVendaOk() : Boolean;
begin

// Se há documento em emissão e falhar comando de cancelamento:
   if (ECF.Documento.Codigo <> 0) And (SWEDA_CancelarDocumento() <> 0) then   
      SWEDA_FecharDocumento ();   // Enviar o comando de fechamento.

// Se O ECF requer a emissão da RZ: Enviar comando de emissão.
   if (ECF.Modo = 2) then SWEDA_EmitirReducaoZ();

// Resultado: Venda permitida e nenhum documento em emissão
   Result := (ECF.Modo = 0) And (ECF.Documento.Codigo = 0);
end;

/////////////////////////////////////////////////////////////////////////////////////////
// Emissão do Cupom Fiscal

procedure TFormExemplo.EmitirCFClick(Sender: TObject);
var i : Integer;
begin

// Prepara o ECF para a emissão de um novo Cupom Fiscal
   if Not ECFVendaOk then
      Exit;

// a. Abertura
   SWEDA_AbrirCupomFiscal();

// Cupom Fiscal em emissão?
   if (ECF.Documento.Codigo = 2) then
   begin

// b. Registro de Itens
     for i := 1 to 4 do
        SWEDA_RegistrarItem ('1', '9870234923001', '1,00', '', 'I1', 'Descrição do produto');
     SWEDA_RegistrarItem ('1,873', '9870234923001', '1,99', '', 'T7,00%', 'Descrição do produto');
// c. Operações de acréscimo, desconto e cancelamento
     SWEDA_AplicarAcrescimoSobreItem ('0,50', 2);
     SWEDA_AplicarDescontoSobreItem ('10%', 1);
     SWEDA_CancelarItem (SWEDA_ProcurarItem ('9870234923001', '1,873'));
     SWEDA_AplicarAcrescimoSubtotal ('1,00');

// d. Desconto em subtotal
     SWEDA_AplicarDescontoSubtotal ('50%');

// e. Recebimento
     SWEDA_RegistrarPagamento ('C. Crédito', '1,00');   // 1,00 em 'C. Débito'
     SWEDA_RegistrarPagamento (2, '0,50');              // 0,50 na 2ª modalidade
     SWEDA_RegistrarPagamento (1);                      // Total não recebido na primeira modalidade

// f. Encerramento
      if (SWEDA_FecharDocumento('<c><ld>Obrigado, volte sempre!<\ld>'#10 +
                                '<c><n>Visite nosso site:<\n> www.sweda.com.br') <> 0) then
         SWEDA_CancelarDocumento();
   end;

// Emite os comprovantes de crédito ou débito 
   EmitirComprovantesTEF();
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Emissão do Comprovante de Operação Não-Fiscal
procedure TFormExemplo.EmitirCNFClick(Sender: TObject);
begin

// Prepara o ECF para emissão de um novo Cupom Fiscal
   if Not ECFVendaOk then
      Exit;

// a. Abertura
   if (SWEDA_AbrirComprovanteNaoFiscal() = 0) then  // Se abriu o comprovante?
   begin
// b. Registro de operações
     SWEDA_RegistrarOperacaoNaoFiscal ('Boletos', '10,00');
     SWEDA_RegistrarOperacaoNaoFiscal ('Boletos', '15,00');
// c. Operações de acréscimo, desconto e cancelamento
     SWEDA_AplicarAcrescimoSobreItem ('10%');
     SWEDA_AplicarDescontoSobreItem ('10%', 2);
     SWEDA_CancelarItem (1);
     SWEDA_AplicarAcrescimoSubtotal ('1,00');
     SWEDA_AplicarDescontoSubtotal ('50%');

// e. Recebimento
     SWEDA_RegistrarPagamento ('Ticket', '1,00');   // 1,00 em Ticket
     SWEDA_RegistrarPagamento (2, '0,50');          // 0,50 na 2ª modalidade
     SWEDA_RegistrarPagamento (1);                  // Total não recebido na primeira modalidade

// f. Encerramento
     if (SWEDA_FecharDocumento() <> 0) then
         SWEDA_CancelarDocumento();
   end;
   
// Emite os comprovantes de crédito ou débito
   EmitirComprovantesTEF();
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Captura de leituras e fita-detalhe via porta de comunicação serial

procedure TFormExemplo.CapturaOnLineClick(Sender: TObject);
var Buffer : array [0..20000] of Char;
begin

   InfoECF.Clear();

// Metodo 1 (com um buffer)
   if (SWEDA_CapturarLeituraX(opOcultarJanela, @Buffer, SizeOf (Buffer)) = 0) Then
       InfoECF.Lines.Text := Buffer;

// Metodo 2 (por mensagens, veja a rotina EventoMensagemECF)
   SWEDA_CapturarLeituraMemoriaFiscal(ECF.Contadores.CRZ, ECF.Contadores.CRZ, true, opOcultarJanela);
   SWEDA_CapturarLeituraParametros(opOcultarJanela);
   SWEDA_CapturarFitaDetalhe (ECF.Contadores.COO, ECF.Contadores.COO, opOcultarJanela);
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Emissão de leituras fiscais e fita-detalhe

procedure TFormExemplo.LeiturasFiscaisClick(Sender: TObject);
begin
   SWEDA_EmitirLeituraX ();
   SWEDA_EmitirLeituraMemoriaFiscal('1', '4', true);
   if (ECF.Modo = 3)  // ECF em Modo de Intervenção Tecnica (MIT)?
      then SWEDA_ImprimirFitaDetalhe(ECF.Contadores.COO, ECF.Contadores.COO);
   SWEDA_EmitirLeituraParametros();
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Emissão de Relatório Gerencial

procedure TFormExemplo.RelatorioClick(Sender: TObject);
begin
   if (SWEDA_AbrirRelatorioGerencial('RELAT.GERENCIAL') = 0) then
   begin
     SWEDA_ImprimirTextoNaoFiscal(chr(22)+chr(129)+'Operador: João Carlos'+Chr(10));
     SWEDA_ImprimirTextoNaoFiscal(chr(22)+chr(163)+'Operador: João Carlos'+chr(10));
     SWEDA_ImprimirTextoNaoFiscal(chr(22)+chr(162)+'Operador: João Carlos');
// ou SWEDA_ImprimirArquivoTexto(Nome do arquivo);
     SWEDA_FecharDocumento();
   end;
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Emissão do Comprovante de Estorno de Pagamento

procedure TFormExemplo.EstornoPagamentoClick(Sender: TObject);
var Mensagem : string;
begin

// Emissão do comprovante não fiscal para transferência entre meios de pagamento
    if (SWEDA_EmitirEstornoPagamento (1, ECF.Venda.MP[1].Total, 3, ECF.Venda.MP[1].Total) <> 0) then
    Begin
      Mensagem := 'Operação: ' + ECF.Operacao.Descricao + #10 +
                  'Erro: ' + ECF.Operacao.Erro.Descricao + ' (' + IntToStr (ECF.Operacao.Erro.Codigo) + ')';
      Application.MessageBox (PChar (Mensagem), 'E R R O', MB_OK);
    end
    else
       EmitirComprovantesTEF();
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Reimpressão de Comprovantes de Crédito ou Débito

procedure TFormExemplo.TEFReimpressaoClick(Sender: TObject);
begin

// Se não emitido comprovante ou se já houve reimpressão:
   if (ECF.TEF.Emitido.Via = 0) or (ECF.TEF.Emitido.Reimpresso) then Exit;  // Ok!

// Se já emitida a 2ª via:
   if (ECF.TEF.Emitido.Via = 2) then
   begin
      SWEDA_ReimprimirDocumento();   // Envia comando de reimpressão automática!
      Exit;                          // Ok!
   end;

// Se emitido comprovante de estorno:
   if (ECF.TEF.Emitido.Estado = 4) then
   begin
      if (SWEDA_AbrirReimpressaoCCDEstorno() <> 0) then
         Exit; // Falha na abertura do comprovante!
      SWEDA_ImprimirTextoNaoFiscal('Reimpressão do comprovante de estorno...');
      SWEDA_FecharDocumento ();
      Exit;    // Ok!
   end;

// Reimpressão do comprovante da operação...
   if (SWEDA_AbrirReimpressaoCCD() <> 0) then
      Exit; // Falha na abertura do comprovante!
   SWEDA_ImprimirTextoNaoFiscal('Reimpressão do comprovante...');
   SWEDA_FecharDocumento ();
// Ok!
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Emissão de 2ª vias de Comprovantes de Crédito ou Débito

procedure TFormExemplo.TEF2ViaClick(Sender: TObject);
begin
   SWEDA_EmitirSegundaVia();
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Emissão de comprovantes para formalização de estorno de crédito ou débito

procedure TFormExemplo.TEFEstornoClick(Sender: TObject);
begin
   if (SWEDA_AbrirCCDEstorno() = 0) then
   begin
      SWEDA_ImprimirTextoNaoFiscal('Emissão do estorno...');
      SWEDA_FecharDocumento ();
   end;
end;


/////////////////////////////////////////////////////////////////////////////////////////
// Diversas informações geradas interface Connect/P

procedure TFormExemplo.InfoClick(Sender: TObject);
   var i : Integer;
begin
   InfoECF.Lines.BeginUpdate();
   InfoECF.Clear();

// Imprime as informações em formato semelhante à Leitura X

// a. Cabeçalho
   InfoECF.Lines.Add (#10 + #10 + ECF.Parametros.RazaoSocial);
   if (ECF.Parametros.NomeFantasia[0] <> #0) then
      InfoECF.Lines.Add (ECF.Parametros.NomeFantasia);
   InfoECF.Lines.Add (ECF.Parametros.Endereco);
   InfoECF.Lines.Add ('CNPJ: ' + ECF.Parametros.CNPJ + #10 +
                      'IE: ' + ECF.Parametros.IE);
   if (ECF.Parametros.IM[0] <> #0) then
      InfoECF.Lines.Add ('IM: ' + ECF.Parametros.IM);

   InfoECF.Lines.Add (#10 + Format ('%-11s %-10s %31s', [ECF.Relogio.Data, ECF.Relogio.Horario, 'COO: ' + ECF.Contadores.COO]) +
                      #10 + 'Movimento do dia: ' + ECF.Movimento.Data);

// b. Contadores
   InfoECF.Lines.Add (#10 +
      '                     CONTADORES' + #10 +
      Format ('%-45s %8s'#10, ['Contador de Reduções Z:', ECF.Contadores.CRZ]) +
      Format ('%-45s %8s'#10, ['Contador de Reinício de Operação: ', ECF.Contadores.CRO]) +
      Format ('%-45s %8s'#10, ['Geral de Operação Não-Fiscal: ', ECF.Contadores.GNF]) +
      Format ('%-45s %8s'#10, ['Comprovante de Crédito ou Débito: ', ECF.Contadores.CDC]) +
      Format ('%-45s %8s'#10, ['Geral Operação Não-Fiscal Cancelada: ', ECF.Contadores.NFC]) +
      Format ('%-45s %8s'#10, ['Geral de Relatório Gerencial: ', ECF.Contadores.GRG]) +
      Format ('%-45s %8s'#10, ['Contador de Cupom Fiscal: ', ECF.Contadores.CCF]) +
      Format ('%-45s %8s'#10, ['Contador de Fita-Detalhe: ', ECF.Contadores.CFD]) +
      Format ('%-45s %8s'#10, ['Cupom Fiscal Cancelado: ', ECF.Contadores.CFC] ));

// Totalizadores Fiscais
   InfoECF.Lines.Add (#10 +
      '                TOTALIZADORES FISCAIS' + #10 +
      Format ('%-31s %22s'#10, ['TOTALIZADOR GERAL:', ECF.Totalizadores.GT]) +
      Format ('%-31s %22s'#10, ['VENDA BRUTA DIÁRIA:', ECF.Totalizadores.VB]) +
      Format ('%-31s %22s'#10, ['CANCELAMENTO ICMS:', ECF.Totalizadores.CT]) +
      Format ('%-31s %22s'#10, ['DESCONTO ICMS:', ECF.Totalizadores.DT]) +
      Format ('%-31s %22s'#10, ['TOTAL DE ISSQN:', ECF.Totalizadores.VLS]) +
      Format ('%-31s %22s'#10, ['CANCELAMENTO ISSQN:', ECF.Totalizadores.CS]) +
      Format ('%-31s %22s'#10, ['DESCONTO ISSQN:', ECF.Totalizadores.DS]) +
      Format ('%54s'#10, ['————————————————————']) +
      Format ('%-31s %22s'#10, ['VENDA LÍQUIDA:', ECF.Totalizadores.VLT]) +
      Format ('%-31s %22s'#10, ['ACRÉSCIMO ICMS:', ECF.Totalizadores.AT]) +
      Format ('%-31s %22s'#10, ['ACRÉSCIMO ISSQN:', ECF.Totalizadores._AS]));

// c. Imposto ICMS
   if (Boolean (ECF.Parametros.T.Itens)) then
   begin
      InfoECF.Lines.Add (#10'                       ICMS'#10 +
                         Format ('%-13s %18s', ['Totalizador', 'Base de Cálculo(' + ECF.Parametros.SimboloMoeda + ')']));
      for i := 1 to ECF.Parametros.T.Itens do
         InfoECF.Lines.Add (Format ('%-13s %18s', [ECF.Parametros.T.Item[i] + '%', ECF.Totalizadores.T[i]]));
   end;

// d. Imposto ISSQN
   if (Boolean (ECF.Parametros.S.Itens)) then
   begin
      InfoECF.Lines.Add (#10'                        ISSQN'#10 +
                         Format ('%-13s %18s', ['Totalizador', 'Base de Cálculo(' + ECF.Parametros.SimboloMoeda + ')']));
      for i := 1 to ECF.Parametros.S.Itens do
         InfoECF.Lines.Add (Format ('%-13s %18s', [ECF.Parametros.S.Item[i] + '%', ECF.Totalizadores.S[i]]));
   end;

// e. Totalizadores Nao-Tributados
    InfoECF.Lines.Add (#10'                    Não Tributados'#10 +
   'Totalizador ' + Format ('%42s', ['Valor Acumulado(' + ECF.Parametros.SimboloMoeda + ')']));

   for i := 1 to ECF.Parametros.nF do
      InfoECF.Lines.Add (Format ('F%d  %50s', [i, ECF.Totalizadores.F[i]]));
   for i := 1 to ECF.Parametros.nI do
      InfoECF.Lines.Add (Format ('I%d  %50s', [i, ECF.Totalizadores.I[i]]));
   for i := 1 to ECF.Parametros.nN do
      InfoECF.Lines.Add (Format ('N%d  %50s', [i, ECF.Totalizadores.N[i]]));
   for i := 1 to ECF.Parametros.nFS do
      InfoECF.Lines.Add (Format ('FS%d %50s', [i, ECF.Totalizadores.FS[i]]));
   for i := 1 to ECF.Parametros.nIS do
      InfoECF.Lines.Add (Format ('IS%d %50s', [i, ECF.Totalizadores._IS[i]]));
   for i := 1 to ECF.Parametros.nNS do
      InfoECF.Lines.Add (Format ('NS%d %50s', [i, ECF.Totalizadores.NS[i]]));

// f. Totalizadores Não-Fiscais
   InfoECF.Lines.Add (#10 + '               TOTALIZADORES NÃO FISCAIS');

   if (Boolean (ECF.Parametros.ONF.Itens)) then
   begin
      InfoECF.Lines.Add (Format ('Nº %-22.22s %-4.4s %23.23s', ['Relatório', 'CON', 'Valor Acumulado ('+ ECF.Parametros.SimboloMoeda + ')']));
      for i := 1 to ECF.Parametros.ONF.Itens do
         InfoECF.Lines.Add (Format ('%-02d %-22.22s %-4.4s %23.23s', [i, Format ('%s (%1.1s)', [ECF.Parametros.ONF.Item[i].Denominacao, ECF.Parametros.ONF.Item[i].Sinal]), ECF.Contadores.CON[i], ECF.Totalizadores.ONF[i]]));
      InfoECF.Lines.Add (
         Format ('%54s'#10, ['————————————————————']) +
         Format ('%-33.33s %20.20s'#10, ['Total Operacoes Não Fiscais: ', ECF.Totalizadores.VLNF]) + #10);
   end;

   InfoECF.Lines.Add (
     Format ('%-33s %20.20s'#10, ['Desconto Não Fiscais: ', ECF.Totalizadores.DNF]) +
     Format ('%-33s %20.20s'#10, ['Acréscimo não Fiscais: ', ECF.Totalizadores.ANF]) +
     Format ('%-33s %20.20s'#10, ['Cancelamento Não Fiscais: ', ECF.Totalizadores.CNF]));

// g. Relatório Gerencial
   if (Boolean (ECF.Parametros.RG.Itens)) then
   begin
      InfoECF.Lines.Add (#10 + '                 RELATÓRIO GERENCIAL' + #10 +
                         Format ('Nº %-30s %20s', ['Relatório', 'CER']));
      for i := 1 to ECF.Parametros.RG.Itens do
         InfoECF.Lines.Add (Format ('%-2d %-30s %20s', [i, ECF.Parametros.RG.Item[i].Titulo, ECF.Contadores.CER[i]]));
   end;

// h. Totalizadores de Meio de Pagamento
   InfoECF.Lines.Add (#10 + '                 MEIOS DE PAGAMENTO');
   for i := 1 to ECF.Parametros.MP.Itens do
         InfoECF.Lines.Add (Format ('%-2d %-30s %20s', [i, ECF.Parametros.MP.Item[i].Denominacao, ECF.Totalizadores.MP[i]]));
   InfoECF.Lines.Add (Format (#10 + 'Troco: %47s', [ECF.Totalizadores.Troco]));

// i. Informações complementares...
   InfoECF.Lines.Add (#10 +
      Format ('%-30s %23s', ['Comprovante Não Emitido:', ECF.Contadores.NCN]) +
      Format (#10'%-30s %23s', ['MFD:', ECF.MFD.NumeroSerial]) + #10 +

// j. Rodapé...
      #10 + ECF.ECF.Marca + ' ' + ECF.ECF.Modelo + #10 +
      ECF.ECF.Tipo + ' VERSÃO: ' + ECF.ECF.SoftwareBasico.Versao + ' ECF: ' + ECF.Parametros.Caixa + #10 +
      'LJ: ' + ECF.Parametros.Loja + ' OPR: ' + ECF.Indicadores.Operador + #10 +
      'FAB: ' + ECF.ECF.NumeroSerie);

   InfoECF.Lines.EndUpdate();
end;


procedure TFormExemplo.MemoriaFiscalClick(Sender: TObject);
var
   RZ : TInfoRZMF;
   i  : Integer;
begin

   if (SWEDA_ObterRegistroRZ (@RZ, SizeOf (RZ), '9999', '') = 0) then
   begin
      InfoECF.Clear;
      InfoECF.Lines.Add (
         'Modelo:          ' + RZ.Modelo + #10 +
         'FAB:             ' + RZ.FAB + #10 +
         'Tipo:            ' + RZ.Tipo + #10 +
         'ECF:             ' + RZ.ECF + #10 +
         'Usuário Nº:      ' + IntToStr (RZ.SequencialUsuario) + #10 +
         'C.N.P.J.:        ' + RZ.CNPJ + #10 +
         'I.E.:            ' + RZ.IE);

      if (Boolean (RZ.IM[0])) then
         InfoECF.Lines.Add ('I.M.:        ' + RZ.IM);

      InfoECF.Lines.Add (
         'MFD:              ' + RZ.MFD + #10 +
         'GT:               ' + RZ.Moeda + RZ.GT.ValorAcumulado + #10#10 +
         'CRZ:              ' + RZ.CRZ + #10 +
         'COO:              ' + RZ.COO + #10 +
         'Emissão:          ' + RZ.Data + ' ' + RZ.Horario + #10 +
         'Movimento do dia: ' + RZ.Dia + #10 +
         'COO inicial:      ' + RZ.COOi + #10 +
         'CRO:              ' + RZ.CRO+ #10);

      if (AnsiString (RZ.RZf.COO) <> '') then
         InfoECF.Lines.Add (
            'Redução final' + #10 +
            '   CRZ:              ' + RZ.RZf.CRZ + #10 +
            '   COO:              ' + RZ.RZf.COO + #10 +
            '   Emissão:          ' + RZ.RZf.Data + ' ' + RZ.RZf.Horario + #10 +
            '   Movimento do dia: ' + RZ.RZf.Dia + #10 +
            '   COO inicial:      ' + RZ.RZf.COOi + #10 +
            '   CRO:              ' + RZ.RZf.CRO + #10);


      InfoECF.Lines.Add (
         'Venda Líquida ICMS: ' + RZ.Moeda + RZ.VLICMS + #10 +
         'Venda Bruta ISSQN:  ' + RZ.Moeda + RZ.VBICMS + #10 +
         'Venda Líquida ICMS: ' + RZ.Moeda + RZ.VLISSQN + #10 +
         'Venda Bruta ISSQN:  ' + RZ.Moeda + RZ.VBISSQN +  #10#10 +

         'DT=desconto ICMS  DS=desconto ISSQN  ' +
         'AT=acréscimo ICMS  AS=acréscimo ISSQN  ' +
         'CT=canc. ICMS  CS=canc. ISSQN  ' +
         'ON=operação não-fiscal  VB=Venda Bruta' + #10);

      for i := 1 to (RZ.Totalizadores-1) do
         InfoECF.Text := InfoECF.Text +
             RZ.Totalizador[i].Legenda + '=' + RZ.Moeda + RZ.Totalizador[i].ValorAcumulado + ' ';

      InfoECF.SetFocus();
   end;
end;


procedure TFormExemplo.DetectarECFClick(Sender: TObject);
var
   Porta      : SmallInt;
   Velocidade : Integer;
begin

   if (SWEDA_DetectarECF(0, @Porta, @Velocidade) = 0) then
      Application.MessageBox ('ECF não detectado, verifique a impressora!', 'Detecção do ECF', MB_OK)
   else
      Application.MessageBox (PChar (
          'ECF Detectado!' + #13#10#10 +

          'Porta: ' + IntToStr (Porta) + #13#10 +
          'Velocidade ' + IntToStr (Velocidade)), 'Detecção do ECF', MB_OK);
end;

procedure TFormExemplo.CapturaMFDClick(Sender: TObject);
var
NomeArquivo : array [0..512] of Char;
begin
   if (SWEDA_CapturarDispositivo (opCapturarMFD, opMostrarJanela + opAutoDetectarECF + opCancelamento, @NomeArquivo, SizeOf (NomeArquivo)) = 0) then
      Application.MessageBox (PChar ('Memória de fita-detalhe transferida para o arquivo: ' + NomeArquivo), 'CAPTURA', MB_OK);
end;

procedure TFormExemplo.ArquivoSintegeraClick(Sender: TObject);
begin

  if (ArquivoDestino.Execute = false) then
     Exit;

  if (OpcoesSintegra.ShowModal() <> mrOk) then
     Exit;

  if (SWEDA_ArquivoSINTEGRA2004 (
         ArquivoDestino.FileName,
         OpcoesSintegra.DataInicial.Text,
         OpcoesSintegra.DataFinal.Text,
         nil,
         OpcoesSintegra.Conteudo,
         opMostrarJanela,
         '',
         'C:\LOG.TXT') <> 0) then
    InfoECF.Lines.LoadFromFile ('C:\LOG.TXT')
 else
    InfoECF.Lines.LoadFromFile (ArquivoDestino.FileName);
end;

end.



