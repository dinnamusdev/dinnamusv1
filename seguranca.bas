Attribute VB_Name = "seguranca"
Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Double, lpVolumeSerialNumber As Double, lpMaximumComponentLength As Double, lpFileSystemFlags As Double, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Double) As Double

Function VerificaValidadeDaInstalacao(cDisquete, cCdrom, cSerialDisquete, cSerialCD) As Boolean
On Error GoTo skjskdjk

   nRetorno = True

   DoEvents
   cDinnamuS_Seg = LerArquivo(cDisquete & "dinnamus.seg")
   cDinnamuS_cli = LerArquivo(cDisquete & "dinnamus.cli")
     
   cDinnamuS_Seg_Decrip = Base64Decode(cDinnamuS_Seg)
   cDinnamuS_Cli_Decrip = Base64Decode(cDinnamuS_cli)
   
   DoEvents
   If IsNull(cDinnamuS_Seg_Decrip) Or IsNull(cDinnamuS_Cli_Decrip) Then
      MsgBox "Arquivo(s) de Controle CORROMPIDO(S). Entrar em contato com DTI Informatica", vbInformation, "Erro de Autorização"
      nRetorno = False
   Else
      aMatrizCampos = Split(cDinnamuS_Seg_Decrip, "|")
      'Valida as midias
      cSerialCDOrinal = aMatrizCampos(0)
      cSerialDisqueteOriginal = aMatrizCampos(1)
      If cSerialCDOrinal <> cSerialCD Then
         MsgBox "Insira o CD de Instalação << ORIGINAL >> no Drive para Continuar com o processo !!", vbInformation
         nRetorno = False
         GoTo saida
      End If
      If cSerialDisqueteOriginal <> cSerialDisquete Then
         MsgBox "Insira o Disco de Ativação << ORIGINAL >> no Drive para Continuar com o processo !!", vbInformation
         nRetorno = False
         GoTo saida
      End If
      
      nInstalacaoDisponivel = Val(aMatrizCampos(4))
      If nInstalacaoDisponivel = 0 Then
         MsgBox "O numero de instalações do disquete esta ESGOTADO." & vbCrLf & "Caso necessite de uma licença extra entre em contato com DTI Informatica", vbInformation
         nRetorno = False
      Else
          nInstalacaoDisponivel = nInstalacaoDisponivel - 1
          nPrazoValidade = Val(aMatrizCampos(3))
          cMontaConteudoDoNovoArquivo = ""
          For i = 0 To 3
              cMontaConteudoDoNovoArquivo = cMontaConteudoDoNovoArquivo & IIf(Len(Trim(cMontaConteudoDoNovoArquivo)) > 0, "|", "") & aMatrizCampos(i)
          Next
          'monta conteudo do disquete
          cMontaConteudoDoNovoArquivoDisquete = Base64Encode(cMontaConteudoDoNovoArquivo & "|" & nInstalacaoDisponivel)
          Kill (cDisquete & "dinnamus.seg")
          nIdArquivoDisquete = CriarArquivo(cDisquete & "dinnamus.seg")
          nRet = GravaLinhaNoArquivo(nIdArquivoDisquete, cMontaConteudoDoNovoArquivoDisquete)
          Close #nIdArquivoDisquete
          'monta conceudo do arquivo de seg. do hd
          Dim vLocal As String
          vLocal = cGetSystemDirectory
          cLetraHD = Left(vLocal, 3)
          cSerialHD = GetSerialNumber(cLetraHD)
          DoEvents
          If Dir(vLocal & "\dinnamus.seg") = "DINNAMUS.SEG" Then
             Kill (cLetraHD & "dinnamus.seg")
          End If
          cMontaConteudoDoNovoArquivoHD = Base64Encode(cMontaConteudoDoNovoArquivo & "|" & nInstalacaoDisponivel & "|" & date & "|" & cSerialHD)
          DoEvents
          
          nIdArquivoHD = CriarArquivo(vLocal & "\dinnamus.seg")
          DoEvents
          nRet = GravaLinhaNoArquivo(nIdArquivoHD, cMontaConteudoDoNovoArquivoHD)
          Close #nIdArquivoHD
          FileCopy cDisquete & "dinnamus.cli", vLocal & "\dinnamus.cli"
          MsgBox "Instalação Ativada com sucesso !!!!", vbInformation
          nRetorno = True
      End If
   End If
  
saida:


VerificaValidadeDaInstalacao = nRetorno
Exit Function
skjskdjk:
MsgBox "Ocorreu um erro durante a ativação. Entre em contato com DTI Informatica", vbInformation
Resume Next
End Function

Function Base64Encode(inData)
  'rfc1521
  '2001 Antonin Foller, PSTRUH Software, http://pstruh.cz
  Const Base64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
  Dim cOut, sOut, i
  
  'For each group of 3 bytes
  For i = 1 To Len(inData) Step 3
    Dim nGroup, pOut, sGroup
    
    'Create one double from this 3 bytes.
    nGroup = &H10000 * asc(Mid(inData, i, 1)) + _
      &H100 * MyASC(Mid(inData, i + 1, 1)) + MyASC(Mid(inData, i + 2, 1))
    
    'Oct splits the double to 8 groups with 3 bits
    nGroup = Oct(nGroup)
    
    'Add leading zeros
    nGroup = String(8 - Len(nGroup), "0") & nGroup
    
    'Convert to base64
    pOut = Mid(Base64, CLng("&o" & Mid(nGroup, 1, 2)) + 1, 1) + _
      Mid(Base64, CLng("&o" & Mid(nGroup, 3, 2)) + 1, 1) + _
      Mid(Base64, CLng("&o" & Mid(nGroup, 5, 2)) + 1, 1) + _
      Mid(Base64, CLng("&o" & Mid(nGroup, 7, 2)) + 1, 1)
    
    'Add the part to output string
    sOut = sOut + pOut
    
    'Add a new line for each 76 chars in dest (76*3/4 = 57)
    If (i + 2) Mod 57 = 0 Then sOut = sOut + vbCrLf
  Next
  Select Case Len(inData) Mod 3
    Case 1: '8 bit final
      sOut = Left(sOut, Len(sOut) - 2) + "=="
    Case 2: '16 bit final
      sOut = Left(sOut, Len(sOut) - 1) + "="
  End Select
  Base64Encode = sOut
End Function

Function MyASC(OneChar)
  If OneChar = "" Then MyASC = 0 Else MyASC = asc(OneChar)
End Function

Function Base64Decode(ByVal base64String)
On Error GoTo Erro
  'rfc1521
  '1999 Antonin Foller, PSTRUH Software, http://pstruh.cz
  DoEvents
  Const Base64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
  Dim dataLength, sOut, groupBegin
  
  'remove white spaces, if any
  base64String = Replace(base64String, vbCrLf, "")
  base64String = Replace(base64String, vbCr, "")
  base64String = Replace(base64String, vbLf, "")
  base64String = Replace(base64String, vbTab, "")
  base64String = Replace(base64String, " ", "")
  
  'The source must consists from groups with len of 4 chars
  dataLength = Len(base64String)
  If dataLength Mod 4 <> 0 Then
   ' Err.Raise 1, "Base64Decode", "Bad Base64 string."
    Base64Decode = Null
    Exit Function
  End If

  
  ' Now decode each group:
  For groupBegin = 1 To dataLength Step 4
    Dim numDataBytes, CharCounter, thisChar, thisData, nGroup, pOut
    ' Each data group encodes up To 3 actual bytes.
    numDataBytes = 3
    nGroup = 0

    For CharCounter = 0 To 3
      ' Convert each character into 6 bits of data, And add it To
      ' an integer For temporary storage.  If a character is a '=', there
      ' is one fewer data byte.  (There can only be a maximum of 2 '=' In
      ' the whole string.)

      thisChar = Mid(base64String, groupBegin + CharCounter, 1)
      If thisChar = "=" Then
        numDataBytes = numDataBytes - 1
        thisData = 0
      Else
        thisData = InStr(Base64, thisChar) - 1
      End If
      If thisData = -1 Then
        Err.Raise 2, "Base64Decode", "Bad character In Base64 string."
        Exit Function
      End If

      nGroup = 64 * nGroup + thisData
    Next
    
    'Hex splits the double to 6 groups with 4 bits
    nGroup = Hex(nGroup)
    
    'Add leading zeros
    nGroup = String(6 - Len(nGroup), "0") & nGroup
    
    'Convert the 3 byte hex integer (6 chars) to 3 characters
    pOut = Chr(CByte("&H" & Mid(nGroup, 1, 2))) + _
      Chr(CByte("&H" & Mid(nGroup, 3, 2))) + _
      Chr(CByte("&H" & Mid(nGroup, 5, 2)))
    
    'add numDataBytes characters to out string
    sOut = sOut & Left(pOut, numDataBytes)
  Next

  Base64Decode = sOut

Exit Function
Erro:
MsgBox "Ocorreu um erro durante a ativação. Entre em contato com DTI Informatica", vbInformation
Resume Next
End Function

  Function GetSerialNumber(ByVal Unidade As String) As String
    Dim lVSN As Double, nRet As Double, s1 As String
    Dim sTmp As String
    On Error Resume Next
    
    'Reserva espaço para os string que serão passados para a API
    
    s1 = Space$(255)
    nRet = GetVolumeInformation(Unidade, s1, Len(s1), _
      lVSN, 0&, 0&, vbNullString, 0&)
    's1 terá o label da unidade
    'lVSN terá o serial number
    
    'Numero IVSN (serial number) é convertido _
     para hexadecimal para ser mostrado como no DIR
    sTmp = Hex$(lVSN)
    
     GetSerialNumber = Left$(sTmp, 4) & "-" & Right$(sTmp, 4)
    
End Function

Function VerSeAInstalacaoEValida() As Boolean
On Error GoTo sdkjdkjdsk
    Dim vLocal As String
    
    vLocal = cGetSystemDirectory
    cDinnamuS_Seg = LerArquivo(vLocal & "\dinnamus.seg")
    If cDinnamuS_Seg = "53" Then
        VerSeAInstalacaoEValida = False
    Else
        cStrinDecodificada = Base64Decode(cDinnamuS_Seg)
        aMatrizCampos = Split(cStrinDecodificada, "|")
        cValidade = aMatrizCampos(3)
        cDataAtivacao = aMatrizCampos(5)
        cSerialHD = aMatrizCampos(6)
        cSerialHDEmUso = GetSerialNumber(Left(vLocal, 3))
        If cSerialHD <> cSerialHDEmUso Then
           MsgBox "O DinnamuS não esta autorizado e ser executado neste Computador. Contate a DTI Informatica para receber uma ativação", vbInformation
           VerSeAInstalacaoEValida = False
        Else
           If Val(cValidade) <> 0 Then
                nMesesEmUso = DateDiff("M", cDataAtivacao, date)
                If nMesesEmUso > Val(cValidade) Then
                   MsgBox "A validade desta COPIA EXPIROU. Favor entrar em contato com a DTI Informatica para Renovar sua Licença de uso", vbInformation
                   VerSeAInstalacaoEValida = False
                Else
                   VerSeAInstalacaoEValida = True
                End If
            Else
                VerSeAInstalacaoEValida = True
            End If
        End If
    End If

Exit Function
sdkjdkjdsk:
MsgBox Err.Description
 
End Function

Function Ler_E_Valida_instalacão() As Variant
On Error GoTo sdkjdkjdsk
    Dim arrDadosCadastro As Variant
    Dim vLocal As String
    vLocal = cGetSystemDirectory
    'bloco que precisa ser removido
    Ler_E_Valida_instalacão = Array(True)
    Exit Function
    
    cDinnamuS_Seg = LerArquivo(vLocal & "\dinnamus.seg")
    cDinnamuS_cli = LerArquivo(vLocal & "\dinnamus.cli")
    If cDinnamuS_Seg = "53" Or cDinnamuS_cli = "53" Then
        Ler_E_Valida_instalacão = Array(False)
    Else
        cStrinDecodificada = Base64Decode(cDinnamuS_Seg)
        arrDadosCadastro = Split(cStrinDecodificada, "|")
        cValidade = arrDadosCadastro(3)
        cDataAtivacao = arrDadosCadastro(5)
        cSerialHD = arrDadosCadastro(6)
        cSerialHDEmUso = GetSerialNumber(Left(vLocal, 3))
        If cSerialHD <> cSerialHDEmUso Then
            MsgBox "O DinnamuS não esta autorizado e ser executado neste Computador. Contate a DTI Informatica para receber uma ativação", vbInformation
            Ler_E_Valida_instalacão = Array(False)
            Exit Function
        Else
            If Val(cValidade) <> 0 Then
                nMesesEmUso = DateDiff("M", cDataAtivacao, date)
                If nMesesEmUso > Val(cValidade) Then
                   MsgBox "A validade desta COPIA EXPIROU. Favor entrar em contato com a DTI Informatica para Renovar sua Licença de uso", vbInformation
                   Ler_E_Valida_instalacão = Array(False)
                   Exit Function
                End If
            End If
            cStrinDecodificada = Base64Decode(cDinnamuS_cli)
            Ler_E_Valida_instalacão = Array(True, cStrinDecodificada)
        End If
    End If

Exit Function
sdkjdkjdsk:
MsgBox Err.Description
'Resume Next
End Function



Function DesativaInstalacao(cDisquete, cCdrom, cSerialDisquete, cSerialCD) As Boolean
On Error GoTo skjskdjk

    Dim vLocal As String
    vLocal = cGetSystemDirectory
    
    nRetorno = True
    cDinnamuS_Seg = LerArquivo(cDisquete & "dinnamus.seg")
    cDinnamuS_cli = LerArquivo(cDisquete & "dinnamus.cli")
      
    cDinnamuS_Seg_Decrip = Base64Decode(cDinnamuS_Seg)
    cDinnamuS_Cli_Decrip = Base64Decode(cDinnamuS_cli)
    
   If IsNull(cDinnamuS_Seg_Decrip) Or IsNull(cDinnamuS_Cli_Decrip) Then
      MsgBox "Arquivo(s) de Controle CORROMPIDO(S). Entrar em contato com DTI Informatica", vbInformation, "Erro de Autorização"
      nRetorno = False
   Else
      aMatrizCampos = Split(cDinnamuS_Seg_Decrip, "|")
      'Valida as midias
      cSerialCDOrinal = aMatrizCampos(0)
      cSerialDisqueteOriginal = aMatrizCampos(1)
      If cSerialCDOrinal <> cSerialCD Then
         MsgBox "Insira o CD de Instalação << ORIGINAL >> no Drive para Continuar com o processo !!", vbInformation
         nRetorno = False
         GoTo saida
      End If
      If cSerialDisqueteOriginal <> cSerialDisquete Then
         MsgBox "Insira o Disco de Ativação << ORIGINAL >> no Drive para Continuar com o processo !!", vbInformation
         nRetorno = False
         GoTo saida
      End If
      nInstalacaoDisponivel = Val(aMatrizCampos(4))
      
          nInstalacaoDisponivel = nInstalacaoDisponivel + 1
          cMontaConteudoDoNovoArquivo = ""
          For i = 0 To 3
              cMontaConteudoDoNovoArquivo = cMontaConteudoDoNovoArquivo & IIf(Len(Trim(cMontaConteudoDoNovoArquivo)) > 0, "|", "") & aMatrizCampos(i)
          Next
          'monta conteudo do disquete
          cMontaConteudoDoNovoArquivoDisquete = Base64Encode(cMontaConteudoDoNovoArquivo & "|" & nInstalacaoDisponivel)
          Kill (cDisquete & "dinnamus.seg")
          nIdArquivoDisquete = CriarArquivo(cDisquete & "dinnamus.seg")
          nRet = GravaLinhaNoArquivo(nIdArquivoDisquete, cMontaConteudoDoNovoArquivoDisquete)
          Close #nIdArquivoDisquete
          'mata o arquivo de seg. do hd
          Kill (vLocal & "\" & "dinnamus.seg")
          Kill (vLocal & "\" & "dinnamus.cli")
          MsgBox "Sua Instalação foi Desativada com sucesso !!!!", vbInformation
          nRetorno = True
   End If
saida:
DesativaInstalacao = nRetorno
Exit Function
skjskdjk:
MsgBox "Ocorreu um erro durante a desativação. Entre em contato com DTI Informatica", vbInformation
End Function




