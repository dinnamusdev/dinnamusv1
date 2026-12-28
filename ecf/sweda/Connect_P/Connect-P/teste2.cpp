#include <iostream>
#include <string>
#include "connectc.h"

using namespace std;

int main(int argc, char* argv[])
{
  int ret=1;
  char nada='a';

  ret = ECF_AbrePortaSerial();
  cout << "\nAbrePortaSerial retorno: " << ret << "\n" << endl;
  if(ret)
  {
	//ret = ECF_ReducaoZ("19022008", "091500");
	//cout << "\nReducaoZ retorno: " << ret << "\n" << endl;
	ret = ECF_AbreCupomMFD("53.485.215/0001-06", "Anderson Figueredo Gomes", " ");
	cout << "\nAbreCupomMFD retorno: " << ret << "\n" << endl;
	ret = ECF_VendeItem("98765432109874", "Produto teste", "I1", "I", "1", 2, "1,23", "$", "0001");
	cout << "\nVendeItem retorno: " << ret << "\n" << endl;
	ret = ECF_VendeItem("98765432109874", "Produto teste", "I1", "F", "9999999", 3, "1,68", "%", "125");
	cout << "\nVendeItem retorno: " << ret << "\n" << endl;
	ret = ECF_CancelaCupomMFD("", "", "");
	cout << "\nCancelaCupomMFD retorno: " << ret << "\n" << endl;
	//ret = ECF_LeituraX();
	//cout << "\nLeituraX retorno: " << ret << "\n" << endl;
	ret = ECF_FechaPortaSerial();
	cout << "\nFechaPortaSerial retorno: " << ret << "\n" << endl;
  }
  //while (nada!='q') cin >> nada;
}
