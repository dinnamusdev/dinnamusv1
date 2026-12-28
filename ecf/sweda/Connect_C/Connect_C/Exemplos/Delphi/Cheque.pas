unit Cheque;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, Buttons;

type
  TFormCheque = class(TForm)
    Label1: TLabel;
    Edit1: TEdit;
    BitBtn1: TBitBtn;
    procedure BitBtn1Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FormCheque: TFormCheque;

implementation

uses principal;

{$R *.dfm}

procedure TFormCheque.BitBtn1Click(Sender: TObject);
begin
        FormPrincipal.NomeMoeda:=Edit1.Text;
end;

end.
