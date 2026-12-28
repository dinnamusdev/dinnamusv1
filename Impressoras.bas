Attribute VB_Name = "Impressoras"
Public pImpressoras As New FUNCOES_EXTRAS.Impressoras

Function VerificaArquivoDeConfiguracoes() As Boolean
On Error GoTo sdkjdkjdsk

    Dim vLocal, vLojaInicial, cNomeDoArquivo As String
    
    VerificaArquivoDeConfiguracoes = False
    
    vLocal = APIs.VerificarDiretorioWindows
    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        SeleImpressora.InicioSistema = True
        SeleImpressora.Show 1
    End If
    Dim aMatrizCampos As Variant
    
    cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    vLojaInicial = IIf(Len(Trim(aMatrizCampos(5))) > 0, aMatrizCampos(5), "")
    If Len(vLojaInicial) > 0 Then
        VerificaArquivoDeConfiguracoes = True
        Exit Function
    End If

Exit Function
sdkjdkjdsk:
MsgBox Err.Description
Resume Next
End Function

Function GetLojaDeTrabalho() As String
On Error GoTo Erro

Dim vLojaInicial As String
If Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServidorCentral")) = "1" Then
  GetLojaDeTrabalho = nLojaAtualBancoDinnamus
Else
    vLojaInicial = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva")
    If Len(Trim(vLojaInicial)) > 0 Then
        GetLojaDeTrabalho = vLojaInicial
    Else
        GetLojaDeTrabalho = ""
    End If
End If
Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function
Function VerificarSeEBancoDeFilial() As Integer
Dim clDadosUs
Dim cnConexao As New ADODB.Connection


End Function
Function GetImpressoraCotacao() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    'vLocal = APIs.VerificarDiretorioWindows

    'vCnf = Dir(vLocal & "ConfDin.cfg")
    'If vCnf = Empty Then
    '    GetImpressoraCotacao = "LPT1:"
    'End If
    'cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    'aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCotacao")
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "LPT1", Replace(vRetorno, ":", ""))
    If Len(vRetorno) > 0 Then
        GetImpressoraCotacao = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraOrcamento() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portOrcamento")
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "", Replace(vRetorno, ":", ""))
    If Len(vRetorno) > 0 Then
        GetImpressoraOrcamento = vRetorno
        Exit Function
    End If
Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraCarne() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vLocal = APIs.VerificarDiretorioWindows

    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        GetImpressoraCarne = "LPT1:"
    End If
    cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    vRetorno = IIf(Len(Trim(aMatrizCampos(2))) > 0, aMatrizCampos(2), "LPT1:")
    If Len(vRetorno) > 0 Then
        GetImpressoraCarne = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraComprovante() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portComprovante")
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "", Replace(vRetorno, ":", ""))
    If Len(vRetorno) > 0 Then
        GetImpressoraComprovante = vRetorno
        Exit Function
    End If
Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraCaixa() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portRelatorio")
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "", Replace(vRetorno, ":", ""))
    If Len(vRetorno) > 0 Then
        GetImpressoraCaixa = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function
