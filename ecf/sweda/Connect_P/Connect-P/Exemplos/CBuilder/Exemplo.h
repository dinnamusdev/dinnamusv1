//---------------------------------------------------------------------------
#ifndef ExemploH
#define ExemploH
//---------------------------------------------------------------------------
#include <Classes.hpp>
#include <Controls.hpp>
#include <StdCtrls.hpp>
#include <Forms.hpp>
#include <ComCtrls.hpp>
#include <ExtCtrls.hpp>
#include <Grids.hpp>
#include "cgauges.h"
#include <Dialogs.hpp>
//---------------------------------------------------------------------------
class TFormExemplo : public TForm
{
__published:	// IDE-managed Components
        TRichEdit *InfoECF;
        TStatusBar *StatusECF;
        TPanel *PainelComandos;
        TButton *EmitirCF;
        TButton *CNF;
        TButton *EmitirEP;
    TButton *ConfigurarECF;
    TButton *Informacoes;
        TButton *LeiturasOnLine;
        TButton *EmitirRG;
        TButton *LeiturasFiscais;
    TGroupBox *gbTEF;
        TButton *TEF2Via;
        TButton *TEFEstorno;
        TButton *TEFReimpressao;
    TButton *MemoriaFiscal;
    TButton *DetectarECF;
    TButton *Button2;
    TButton *ArquivoSintegra;
    TOpenDialog *ArquivoDestino;
        void __fastcall TEF2ViaClick(TObject *Sender);
        void __fastcall TEFReimpressaoClick(TObject *Sender);
        void __fastcall TEFEstornoClick(TObject *Sender);
        void __fastcall EmitirCFClick(TObject *Sender);
        void __fastcall CNFClick(TObject *Sender);
        void __fastcall EmitirEPClick(TObject *Sender);
        
        void __fastcall ConfigurarECFClick(TObject *Sender);
        void __fastcall LeiturasOnLineClick(TObject *Sender);
        void __fastcall EmitirRGClick(TObject *Sender);
        void __fastcall LeiturasFiscaisClick(TObject *Sender);
        void __fastcall InformacoesClick(TObject *Sender);
        
        
        
    
    
    
    
    void __fastcall MemoriaFiscalClick(TObject *Sender);
    
    
    
    void __fastcall DetectarECFClick(TObject *Sender);
    void __fastcall Button2Click(TObject *Sender);
    void __fastcall ArquivoSintegraClick(TObject *Sender);
    
    
private:	// User declarations
public:		// User declarations
        __fastcall TFormExemplo(TComponent* Owner);
};
//---------------------------------------------------------------------------
extern PACKAGE TFormExemplo *FormExemplo;
//---------------------------------------------------------------------------
#endif
