unit Sintegra;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, Mask, StdCtrls, Buttons;

type
  TFormSintegra = class(TForm)
    Label1: TLabel;
    Label2: TLabel;
    Label3: TLabel;
    Label4: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    Label7: TLabel;
    Label8: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    Label11: TLabel;
    Label12: TLabel;
    Label13: TLabel;
    Edit1: TEdit;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    Edit2: TEdit;
    Edit3: TEdit;
    Edit4: TEdit;
    Edit5: TEdit;
    Edit6: TEdit;
    Edit7: TEdit;
    MaskEdit3: TMaskEdit;
    MaskEdit4: TMaskEdit;
    MaskEdit5: TMaskEdit;
    Edit8: TEdit;
    BitBtn1: TBitBtn;
    Label14: TLabel;
    Label15: TLabel;
    procedure BitBtn1Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FormSintegra: TFormSintegra;

implementation

uses principal, funcoesapoio, declaracoes, Retorno;

{$R *.dfm}

procedure TFormSintegra.BitBtn1Click(Sender: TObject);
var tipo:integer;
begin

        FormPrincipal.Statusbar1.Panels[0].Text:='Relatorio Sintegra MFD'; WaitProcess;

        FormPrincipal.Memo1.Lines.Add('Relatório Sintegra MFD:'+inttostr(Resposta));
        FormPrincipal.Memo1.Lines.Add('');

        tipo:=63;
        Resposta:=ECF_RelatorioSintegraMFD(tipo, edit1.text, maskEdit1.Text,maskEdit2.text,edit2.text,edit3.text,edit4.text,edit5.text,edit6.text,edit7.text,maskEdit3.Text, maskedit4.text,maskEdit5.text,edit8.text);

        VerificaRetornoFuncao(Resposta);

        if Resposta = 1 then
                if MessageDlg('Deseja abrir o arquivo SINTEGRA.TXT?', mtConfirmation, [mbYes, mbNo], 0) = mrYes then begin
                      FormPrincipal.OpenDialog1.FileName:='SINTEGRA.TXT' ;
                      FormPrincipal.OpenDialog1.Execute;
                      FormRetorno.Caption:=FormPrincipal.OpenDialog1.FileName;
                      FormRetorno.RichEdit1.Lines.LoadFromFile(FormPrincipal.OpenDialog1.FileName);
                      FormRetorno.Show;
                end;

end;

end.
