//---------------------------------------------------------------------------
#include <vcl.h>
#include "ConnectP.H"

#pragma hdrstop
USERES("ExemploCBuilder.res");
USEFORM("Exemplo.cpp", FormExemplo);
USELIB("SWTECF.lib");
USEFORM("OpcoesSintegra.cpp", OpcoesSintegra);
//---------------------------------------------------------------------------
WINAPI WinMain(HINSTANCE, HINSTANCE, LPSTR, int)
{
        try
        {
                 Application->Initialize();
                 Application->CreateForm(__classid(TFormExemplo), &FormExemplo);
        Application->CreateForm(__classid(TOpcoesSintegra), &OpcoesSintegra);
        Application->Run();
        }
        catch (Exception &exception)
        {
                 Application->ShowException(&exception);
        }
        return 0;
}
//---------------------------------------------------------------------------






