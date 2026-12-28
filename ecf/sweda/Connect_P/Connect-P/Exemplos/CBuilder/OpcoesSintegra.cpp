//---------------------------------------------------------------------------
#include <vcl.h>
#pragma hdrstop

#include "OpcoesSintegra.h"
//---------------------------------------------------------------------------
#pragma package(smart_init)
#pragma resource "*.dfm"
TOpcoesSintegra *OpcoesSintegra;
//---------------------------------------------------------------------------
__fastcall TOpcoesSintegra::TOpcoesSintegra(TComponent* Owner)
    : TForm(Owner)
{  
}
//---------------------------------------------------------------------------


void __fastcall TOpcoesSintegra::OkClick(TObject *Sender)
{  Conteudo = 0;

   if (Tipo10->Checked)
      Conteudo |= opSintegraTipo10;

   if (Tipo11->Checked)
      Conteudo |= opSintegraTipo11;

   if (Tipo60M->Checked)
      Conteudo |= opSintegraTipo60M;

   if (Tipo60A->Checked)
      Conteudo |= opSintegraTipo60A;

   if (Tipo60D->Checked)
      Conteudo |= opSintegraTipo60D;

   if (Tipo60I->Checked)
      Conteudo |= opSintegraTipo60I;

   if (Tipo60R->Checked)
      Conteudo |= opSintegraTipo60R;

   if (Tipo75->Checked)
      Conteudo |= opSintegraTipo75;

   if (Tipo90->Checked)
      Conteudo |= opSintegraTipo90;

   ModalResult = mrOk;
}
//---------------------------------------------------------------------------
void __fastcall TOpcoesSintegra::CancelarClick(TObject *Sender)
{  Conteudo = 0;
   ModalResult = mrCancel;
}
//---------------------------------------------------------------------------


void __fastcall TOpcoesSintegra::FormCreate(TObject *Sender)
{  unsigned short day;
   unsigned short month;
   unsigned short year;
   Now().DecodeDate(&year, &month, &day);
   if (--month == 0)
   {  month = 12;
      year--;
   }
   DataInicial->Text = AnsiString() + month + "/" + year;
   DataFinal->Text = "";
}
//---------------------------------------------------------------------------

