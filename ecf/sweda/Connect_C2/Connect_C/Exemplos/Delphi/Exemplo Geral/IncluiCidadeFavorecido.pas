unit IncluiCidadeFavorecido;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, Buttons;

type
  TFormCidadeFavorecido = class(TForm)
    Label1: TLabel;
    Label2: TLabel;
    Edit1: TEdit;
    Edit2: TEdit;
    BitBtn1: TBitBtn;
    procedure BitBtn1Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FormCidadeFavorecido: TFormCidadeFavorecido;

implementation

uses principal;

{$R *.dfm}

procedure TFormCidadeFavorecido.BitBtn1Click(Sender: TObject);
begin
        FormPrincipal.Cidade:=Edit1.text;
        FormPrincipal.Favorecido:=Edit2.Text;
end;

end.
