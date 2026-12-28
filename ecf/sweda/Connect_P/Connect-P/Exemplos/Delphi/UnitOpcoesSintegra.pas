unit UnitOpcoesSintegra;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ConnectP;

type
  TOpcoesSintegra = class(TForm)
    Ok: TButton;
    gbConteudo: TGroupBox;
    Tipo10: TCheckBox;
    Tipo11: TCheckBox;
    Tipo60A: TCheckBox;
    Tipo60I: TCheckBox;
    Tipo60M: TCheckBox;
    Tipo60R: TCheckBox;
    Tipo75: TCheckBox;
    Tipo90: TCheckBox;
    Tipo60D: TCheckBox;
    Cancelar: TButton;
    GroupBox1: TGroupBox;
    lbDataInicial: TLabel;
    lbDataFinal: TLabel;
    DataInicial: TEdit;
    DataFinal: TEdit;
    procedure CancelarClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure OkClick(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
    Conteudo : SmallInt;
  end;

var
  OpcoesSintegra: TOpcoesSintegra;

implementation


{$R *.dfm}

procedure TOpcoesSintegra.CancelarClick(Sender: TObject);
begin
   Conteudo := 0;
   ModalResult := mrCancel;
end;

procedure TOpcoesSintegra.FormCreate(Sender: TObject);
var
   day, month, year : Word;
begin
   DecodeDate(Now, year, month, day);
   Dec (month);
   if (month = 0) then
   begin
      Dec (year);
      month := 12;
   end;
   DataInicial.Text := AnsiString(IntToStr (month) + '/' + IntToStr (year));
   DataFinal.Text := '';
end;

procedure TOpcoesSintegra.OkClick(Sender: TObject);
begin
   Conteudo := 0;

   if (Tipo10.Checked) then
      Conteudo := Conteudo + opSintegraTipo10;

   if (Tipo11.Checked) then
      Conteudo := Conteudo + opSintegraTipo11;

   if (Tipo60M.Checked) then
      Conteudo := Conteudo + opSintegraTipo60M;

   if (Tipo60A.Checked) then
      Conteudo := Conteudo + opSintegraTipo60A;

   if (Tipo60D.Checked) then
      Conteudo := Conteudo + opSintegraTipo60D;

   if (Tipo60I.Checked) then
      Conteudo := Conteudo + opSintegraTipo60I;

   if (Tipo60R.Checked) then
      Conteudo := Conteudo + opSintegraTipo60R;

   if (Tipo75.Checked) then
      Conteudo := Conteudo + opSintegraTipo75;

   if (Tipo90.Checked) then
      Conteudo := Conteudo + opSintegraTipo90;

   ModalResult := mrOk;
end;

end.
