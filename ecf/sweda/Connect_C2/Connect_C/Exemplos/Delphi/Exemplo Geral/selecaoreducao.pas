unit selecaoreducao;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, Buttons, Mask;

type
  TFormSelReducao = class(TForm)
    Label1: TLabel;
    MaskEdit1: TMaskEdit;
    Label2: TLabel;
    MaskEdit2: TMaskEdit;
    GBTipo: TGroupBox;
    RBSimples: TRadioButton;
    RBCompleta: TRadioButton;
    BitBtn1: TBitBtn;
    procedure BitBtn1Click(Sender: TObject);
    procedure FormShow(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FormSelReducao: TFormSelReducao;

implementation

uses principal;

{$R *.dfm}

procedure TFormSelReducao.BitBtn1Click(Sender: TObject);
begin
        FormPrincipal.cReducaoi:=MaskEdit1.Text;
        FormPrincipal.cReducaof:=MaskEdit2.Text;
        if rbCompleta.Checked then formPrincipal.tipoLeitura:='C'
        else formPrincipal.tipoLeitura:='S';
        Close;
end;

procedure TFormSelReducao.FormShow(Sender: TObject);
begin
        if Height=142 then GbTipo.visible:=false
        else GbTipo.visible:=True;
end;

end.
