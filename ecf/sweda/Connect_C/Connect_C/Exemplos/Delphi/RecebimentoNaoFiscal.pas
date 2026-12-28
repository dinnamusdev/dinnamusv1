unit RecebimentoNaoFiscal;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, Buttons, Mask;

type
  TFormRecebimentoNaoFiscal = class(TForm)
    Label3: TLabel;
    Label5: TLabel;
    MaskEdit1: TMaskEdit;
    ComboBox1: TComboBox;
    Label2: TLabel;
    MaskEdit2: TMaskEdit;
    BitBtn1: TBitBtn;
    procedure FormShow(Sender: TObject);
    procedure BitBtn1Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FormRecebimentoNaoFiscal: TFormRecebimentoNaoFiscal;

implementation

uses principal,funcoesapoio;
{$R *.dfm}

procedure TFormRecebimentoNaoFiscal.FormShow(Sender: TObject);
var i:integer;
begin
        CapturaDadosProgamadosECF(2); // Captura Meios de Pagamento
        for i:=1 to 20 do begin
                if not (MeiosPagamento[i].Legenda='') then Combobox1.Items.ADD(MeiosPagamento[i].Legenda);
        end;
        try
                ComboBox1.Text:=MeiosPagamento[1].Legenda;
        except
        end;

        if FormRecebimentoNaoFiscal.Height=178 then begin
                label3.visible:=true; combobox1.visible:=true;
        end
        else begin
                label3.visible:=false; combobox1.visible:=false;
        end;
end;

procedure TFormRecebimentoNaoFiscal.BitBtn1Click(Sender: TObject);
var valor:string;
begin
        valor:=Maskedit1.Text; virgula:=pos(',',valor);
        Delete(valor, virgula, 1);
        FormPrincipal.ValorInicioDia:=valor;
        FormPrincipal.PagtoInicioDia:=ComboBox1.Text;
        FormPrincipal.Parcelas:=MaskEdit2.Text;
end;

end.
