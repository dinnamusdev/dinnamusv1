//---------------------------------------------------------------------------
#ifndef OpcoesSintegraH
#define OpcoesSintegraH
//---------------------------------------------------------------------------
#include <Classes.hpp>
#include <Controls.hpp>
#include <StdCtrls.hpp>
#include <Forms.hpp>
#include "swmfd.h"

//---------------------------------------------------------------------------
class TOpcoesSintegra : public TForm
{
__published:	// IDE-managed Components
    TButton *Ok;
    TGroupBox *gbConteudo;
    TCheckBox *Tipo10;
    TCheckBox *Tipo11;
    TCheckBox *Tipo60A;
    TCheckBox *Tipo60I;
    TCheckBox *Tipo60M;
    TCheckBox *Tipo60R;
    TCheckBox *Tipo75;
    TCheckBox *Tipo90;
    TButton *Cancelar;
    TCheckBox *Tipo60D;
    TGroupBox *GroupBox1;
    TLabel *lbDataInicial;
    TLabel *lbDataFinal;
    TEdit *DataInicial;
    TEdit *DataFinal;
    void __fastcall OkClick(TObject *Sender);
    void __fastcall CancelarClick(TObject *Sender);
    

    void __fastcall FormCreate(TObject *Sender);
private:	// User declarations
public:		// User declarations
    short int Conteudo;
    __fastcall TOpcoesSintegra(TComponent* Owner);
};
//---------------------------------------------------------------------------
extern PACKAGE TOpcoesSintegra *OpcoesSintegra;
//---------------------------------------------------------------------------
#endif
