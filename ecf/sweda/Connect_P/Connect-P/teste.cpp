#include <iostream>
#include <string>
#include "connectp.h"

using namespace std;

TECFSweda *ECF;

int main(int argc, char* argv[])
{
  int retorno;
  ECF = new TECFSweda;
  retorno = SWEDA_CriarInterface(ECF, sizeof(*ECF), 0);
  cout << "CriarInterface retorno: " << retorno << "\n" << endl;
  retorno = 9;
  retorno = SWEDA_ConectarECF();
  cout << "ConectarECF retorno: " << retorno << "\n" << endl;
  retorno = 9;
  retorno = SWEDA_EmitirLeituraX();
  cout << "EmitirLeituraX retorno: " << retorno << "\n" << endl;
  delete ECF;
  return 0;
}
