program ExemploDelphi;

uses
  Forms,
  Exemplo in 'Exemplo.pas' {FormExemplo},
  ConnectP,
  UnitOpcoesSintegra in 'UnitOpcoesSintegra.pas' {OpcoesSintegra};

{$R *.res}

begin
  Application.Initialize;
  SWEDA_CriarInterface (@ECF, SizeOf (ECF), EventoMensagemECF);
  Application.Title := 'Sweda Connect Perform';
  Application.CreateForm(TFormExemplo, FormExemplo);
  Application.CreateForm(TOpcoesSintegra, OpcoesSintegra);
  Application.Run;
end.
