Attribute VB_Name = "Module1"
Public Declare Function DLLG2_Versao Lib "DLLG2.dll" (ByVal Versao As String, ByVal TamVersao As Long) As String
Public Declare Function DLLG2_IniciaDriver Lib "DLLG2.dll" (ByVal Porta As String) As Long
Public Declare Function DLLG2_EncerraDriver Lib "DLLG2.dll" (ByVal CanalSerial As Long) As Long
Public Declare Function DLLG2_ConfiguraDriver Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal Velocidade As Long, ByVal Paridade As String) As Long
Public Declare Function DLLG2_ObtemNomeLog Lib "DLLG2.dll" (ByVal NomeArquivo As String, ByVal BytesRetorno As Long) As String
Public Declare Function DLLG2_LeTimeout Lib "DLLG2.dll" (ByVal CanalSerial As Long) As Long
Public Declare Function DLLG2_ListaParams Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal NomeParam As String, ByVal TamListaParams As Long) As String
Public Declare Function DLLG2_ExecutaComando Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal Comando As String) As Long
Public Declare Function DLLG2_ObtemCodErro Lib "DLLG2.dll" (ByVal CanalSerial As Long) As Long
Public Declare Function DLLG2_ObtemNomeErro Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal NomeErro As String, ByVal TamanhoNomeErro As Long) As String
Public Declare Function DLLG2_ObtemCircunstancia Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal Circunstancia As String, ByVal TamanhoNomeErro As Long) As String
Public Declare Function DLLG2_ObtemRetornos Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal Retornos As String, ByVal TamRetornos As Long) As String
Public Declare Function DLLG2_Retorno Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal Indice As Long, ByVal NomeRetorno As String, ByVal TamNomeRetorno As Long, ByVal ValorRetorno As String, ByVal TamValorRetorno As Long) As Long


Public Declare Sub DLLG2_DefineTimeout Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal Timeout As Long)
Public Declare Sub DLLG2_AdicionaParam Lib "DLLG2.dll" (ByVal CanalSerial As Long, ByVal NomeParam As String, ByVal ValorParam As String, ByVal TipoParam As Long)
Public Declare Sub DLLG2_SetaArquivoLog Lib "DLLG2.dll" (ByVal NomeArquivo As String)
Public Declare Sub DLLG2_LimpaParams Lib "DLLG2.dll" (ByVal CanalSerial As Long)

Public iRet As Long
Public DLLG2Handle As Long
Public CodErro As Long
Public NomeErro As String
Public Circunstancia As String
Public ValorRetorno As String

