Attribute VB_Name = "Impressoras"
Public Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long


Function VerificaArquivoDeConfiguracoes() As Boolean
On Error GoTo sdkjdkjdsk

    Dim vLocal, vLojaInicial, cNomeDoArquivo As String
    
    VerificaArquivoDeConfiguracoes = False
    
    vLocal = APIs.VerificarDiretorioWindows
    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        seleimpressora.Show 1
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

Sub GeraArquivoDeConfigureacao(impCotacao As String, impOrcamento As String, impCarne As String, impComprovante As String, impCaixa As String, codLojaTrabalho As String)
On Error GoTo sdkjdkjdsk

    nArquivoLivre = FreeFile

    Dim vLocal, cTexto As String

    vLocal = APIs.VerificarDiretorioWindows
    
    cTexto = "ConfDin.cfg"
    
    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf <> Empty Then
        Kill vLocal & "ConfDin.cfg"
    End If
    
    Open vLocal & cTexto For Append Access Write As #nArquivoLivre
    vTexto = IIf(IsNull(impCotacao) Or Len(Trim(impCotacao)) <= 0, "LPT1", impCotacao) & "|#|" & IIf(IsNull(impOrcamento) Or Len(Trim(impOrcamento)) <= 0, "LPT1", impOrcamento) & "|#|" & IIf(IsNull(impCarne) Or Len(Trim(impCarne)) <= 0, "LPT1", impCarne) & "|#|" & IIf(IsNull(impComprovante) Or Len(Trim(impComprovante)) <= 0, "LPT1", impComprovante) & "|#|" & IIf(IsNull(impCaixa) Or Len(Trim(impCaixa)) <= 0, "LPT1", impCaixa) & "|#|" & IIf(IsNull(codLojaTrabalho) Or Len(Trim(codLojaTrabalho)) <= 0, "1", codLojaTrabalho) & "|#|"
    Write #nArquivoLivre, vTexto
    Close #nArquivoLivre


Exit Sub
sdkjdkjdsk:
MsgBox Err.Description
Resume Next
End Sub

Function GetLojaDeTrabalho() As String
On Error GoTo Erro

    Dim vLocal, vLojaInicial As String
    
    vLocal = APIs.VerificarDiretorioWindows

    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        GetLojaDeTrabalho = "1"
    End If
    cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    vLojaInicial = IIf(Len(Trim(aMatrizCampos(5))) > 0, aMatrizCampos(5), "1")
    If Len(vLojaInicial) > 0 Then
        GetLojaDeTrabalho = vLojaInicial
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraCotacao2() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vLocal = APIs.VerificarDiretorioWindows

    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        GetImpressoraCotacao2 = "LPT1:"
    End If
    cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    vRetorno = IIf(Len(Trim(aMatrizCampos(0))) > 0, Right(aMatrizCampos(0), Len(aMatrizCampos(0)) - 1), "")
    If Len(vRetorno) > 0 Then
        GetImpressoraCotacao2 = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraCotacao() As String
On Error GoTo Erro
    
    On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCotacao")
    
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "", Replace(vRetorno, ":", ""))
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
    
    vLocal = APIs.VerificarDiretorioWindows

    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        GetImpressoraComprovante = "LPT1:"
    End If
    cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    vRetorno = IIf(Len(Trim(aMatrizCampos(3))) > 0, aMatrizCampos(3), "LPT1:")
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
    
    vLocal = APIs.VerificarDiretorioWindows

    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        GetImpressoraCaixa = "LPT1:"
    End If
    cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    vRetorno = IIf(Len(Trim(aMatrizCampos(4))) > 0, aMatrizCampos(4), "LPT1:")
    If Len(vRetorno) > 0 Then
        GetImpressoraCaixa = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function




Function GetImpressoraCotacao3() As String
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
        GetImpressoraCotacao3 = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraOrcamento2() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portOrcamento")
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "", Replace(vRetorno, ":", ""))
    If Len(vRetorno) > 0 Then
        GetImpressoraOrcamento2 = vRetorno
        Exit Function
    End If
Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraCarne2() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vLocal = APIs.VerificarDiretorioWindows

    vCnf = Dir(vLocal & "ConfDin.cfg")
    If vCnf = Empty Then
        GetImpressoraCarne2 = "LPT1:"
    End If
    cDinnamuS_Cnf = LerArquivo(vLocal & "ConfDin.cfg")
    aMatrizCampos = Split(cDinnamuS_Cnf, "|#|")
    vRetorno = IIf(Len(Trim(aMatrizCampos(2))) > 0, aMatrizCampos(2), "LPT1:")
    If Len(vRetorno) > 0 Then
        GetImpressoraCarne2 = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraComprovante2() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portComprovante")
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "", Replace(vRetorno, ":", ""))
    If Len(vRetorno) > 0 Then
        GetImpressoraComprovante2 = vRetorno
        Exit Function
    End If
Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Function GetImpressoraCaixa2() As String
On Error GoTo Erro

    Dim vLocal, vRetorno As String
    
    vRetorno = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portRelatorio")
    vRetorno = IIf(Len(Trim(vRetorno)) = 0, "", Replace(vRetorno, ":", ""))
    If Len(vRetorno) > 0 Then
        GetImpressoraCaixa2 = vRetorno
        Exit Function
    End If

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

