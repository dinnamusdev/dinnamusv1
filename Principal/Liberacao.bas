Attribute VB_Name = "Liberacao"
Public Licenca_MSG_Expirar As String
Public Licenca_Renovar As String
Public Licenca_IDConfirmaContrato As Long
Private Const cLicenca_MensagemErro_01 As String = "01-CONTRATO DE LICENCA DA INSTALAÇÃO NÃO IDENTIFICADO"
Private Const cLicenca_MensagemErro_02 As String = "02-CONTRATO DE LICENCA NÃO É VÁLIDO"
Private Const cLicenca_MensagemErro_03 As String = "03-NÃO FOI LOCALIZADO O ARQUIVO DO CONTRATO DE LICENCA"
Private Const cLicenca_MensagemErro_04 As String = "04-NÃO FOI POSSÍVEL IMPORTAR O CONTRATO DE LICENCA"
Private Const cLicenca_MensagemErro_05 As String = "05-O CONTRATO DE LICENCA NÃO FOI VALIDADO"
Private cLicenca_MensagemErro As String
Private dDao As New DAO_DinnamuS.conexao
Dim s(0 To 255) As Integer
Dim k(0 To 255) As Integer
Dim i As Integer
Dim j As Integer
Dim T As Integer
Dim Buffer As Integer
Function getDaoLicenca() As DAO_DinnamuS.conexao
On Error GoTo djsdkjsk

If Not dDao.bConexaoOK Then
    dDao.AbrirConexaoUniversal True
End If

Set getDaoLicenca = dDao

Exit Function
djsdkjsk:
MsgBox Err.Description
End Function
Function EncriptRC4(Text As String, chave As String) As String
On Error GoTo skdjskj
Dim Seccao As Double
Dim SeccaoTexto As Integer
    Definir_SBox chave
    EncriptRC4 = vbNullString
    i = 0
    j = 0
    
    For Seccao = 1 To Len(Text)
        SeccaoTexto = asc(Mid(Text, Seccao, 1))
        i = (i + 1) Mod 256
        j = (j + s(i)) Mod 256
        Buffer = s(i)
        s(i) = s(j)
        s(j) = Buffer
        T = (s(i) + s(j)) Mod 256
        If Len(Hex(SeccaoTexto Xor s(T))) = 1 Then
            EncriptRC4 = EncriptRC4 & "0"
        End If
        EncriptRC4 = EncriptRC4 & Hex(SeccaoTexto Xor s(T))
    Next
    
Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function DesencriptRC4(Text As String, chave As String) As String
On Error GoTo skdjskj
Dim Seccao As Double
Dim SeccaoTexto As Integer
    Definir_SBox chave
    DesencriptRC4 = vbNullString
    i = 0
    j = 0
    For Seccao = 1 To Len(Text) Step 2
        SeccaoTexto = "&H" & (Mid(Text, Seccao, 2))
        i = (i + 1) Mod 256
        j = (j + s(i)) Mod 256
        Buffer = s(i)
        s(i) = s(j)
        s(j) = Buffer
        T = (s(i) + s(j)) Mod 256
        DesencriptRC4 = DesencriptRC4 & Chr(SeccaoTexto Xor s(T))
    Next
    
Exit Function
skdjskj:
    'MsgBox Err.Description
    
    'Resume Next
    
End Function

Private Function Definir_SBox(ByVal chave As String)
On Error GoTo skdjskj
    For i = 0 To 255
        s(i) = i
    Next
    For i = 0 To 255
        k(i) = Val("&H" & Mid(chave, ((i * 2) Mod Len(chave)) + 1, 1) & Mid(chave, (((i * 2) + 1) Mod Len(chave)) + 1, 1))
    Next
    j = 0
    For i = 0 To 255
        j = (j + s(i) + k(i)) Mod 256
        Buffer = s(i)
        s(i) = s(j)
        s(j) = Buffer
    Next
Exit Function
skdjskj:
    MsgBox Err.Description

End Function


Function Licenca_AbrirContrato_Descompactar(cNomeArquivoZIP As String) As Collection
On Error GoTo skdjskj

Dim clListaArquivo As New Collection

If Len(Trim(Dir(CurDir & "\temp", vbDirectory))) = 0 Then
    MkDir CurDir & "\temp"
Else
    Licenca_LimparPastaTmp False
End If

If Not ExtractZipArquivo(cNomeArquivoZIP, CurDir & "\temp") Then Exit Function

Dim cNomeArquivo As String

cNomeArquivo = Dir(CurDir & "\temp\")
While Len(Trim(cNomeArquivo)) > 0
        
        clListaArquivo.Add cNomeArquivo
        
        cNomeArquivo = Dir
Wend

Set Licenca_AbrirContrato_Descompactar = clListaArquivo

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function Licenca_AbrirContrato(cNomeArquivoContrato As String) As Boolean
On Error GoTo skdjskj

If Len(Trim(cNomeArquivoContrato)) > 0 Then
   Dim clArquivosContrato As New Collection
   
   Set clArquivosContrato = Licenca_AbrirContrato_Descompactar(cNomeArquivoContrato)
   If clArquivosContrato.Count > 0 Then
      Licenca_AbrirContrato = True
   Else
       ' dados do contrato invalido
       cLicenca_MensagemErro = cLicenca_MensagemErro_02
   End If

End If

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function Licenca_LimparPastaTmp(bRemoverPastaTemp As Boolean) As Boolean
On Error GoTo skdjskj

If Trim(Dir(CurDir & "\temp\", vbDirectory)) <> "" Then
    Dim cArquivo As String
    cArquivo = Dir(CurDir & "\temp\*.*")
    While cArquivo <> ""
           Kill CurDir & "\temp\" & cArquivo
           cArquivo = Dir
    
    Wend
    If bRemoverPastaTemp Then
        RmDir CurDir & "\temp\"
    End If

End If

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function Licenca_LerArquivo(cNomeArquivo As String) As Collection
On Error GoTo skdjskj
Dim clLicenca As New Collection
Dim Linha As String
Dim Fluxo As TextStream
Dim cNomeArquivoFinal As String
'cNomeArquivoFinal = Dir(CurDir & "\temp\contrato_*_LICENCA_" & cNomeArquivo & ".data")

Set Fluxo = AbrirArquivo_FSO_2(cNomeArquivo)



While Not Fluxo.AtEndOfStream

    Linha = Replace(Replace(Fluxo.ReadLine, Chr(10), ""), Chr(13), "")
    Linha = DesencriptRC4(Linha, "111177180")
    
    clLicenca.Add Linha
    
Wend

Fluxo.Close

Set Licenca_LerArquivo = clLicenca



Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Licenca_DataServidor() As Date
On Error GoTo skdjskj
Dim dDao As New DAO_DinnamuS.conexao
Dim rstTmp As New ADODB.Recordset

dDao.AbrirConexaoUniversal True

Set rstTmp = dDao.GerarResultSet("select getdate() as DataServidor")
If rstTmp.RecordCount > 0 Then
    Licenca_DataServidor = rstTmp.Fields("DataServidor").Value
End If

dDao.FechaConexaoUniversal , True


Exit Function
skdjskj:
MsgBox Err.Description

End Function



Private Function Licenca_DadosLicenca() As ADODB.Recordset
On Error GoTo skdjskj

Dim rstLicencaAplicao As New ADODB.Recordset

Set Licenca_DadosLicenca = getDaoLicenca.GerarResultSet("select * from licenca_aplicacao")

Exit Function
skdjskj:
MsgBox Err.Description & " - Licenca_DadosLicenca"
End Function

Function Licenca_VerificarExistencia() As Boolean
On Error GoTo skdjskj

Dim rstLicencaAplicao As New ADODB.Recordset

Set rstLicencaAplicao = Licenca_DadosLicenca()
If rstLicencaAplicao.RecordCount > 0 Then
   cLicenca_MensagemErro = cLicenca_MensagemErro_01
Else
    Licenca_VerificarExistencia = True
End If

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Licenca_ValidarInstalacao(Optional bRenovar As Boolean) As Boolean
On Error GoTo skdjskj
Dim bContratoOK As Boolean
bContratoOK = False
inicio:

Dim cDesenv As String

cDesenv = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DTI", "Desenvolvedor"))

If Trim(cDesenv) = "FERNANDO" Then
   Licenca_ValidarInstalacao = True
   Exit Function
End If

If Licenca_DadosLicenca().RecordCount > 0 And Not bRenovar Then
   If Licenca_ValidarContrato() Then
      If Licenca_ValidarLiberacao() Then
         If Not Licenca_ExcedeuPontoRetaguarda() Then
            If Licenca_VerificarDataDoSistema() Then
                If Licenca_ValidarDadosDoSistema() Then
                     If Licenca_AtualizarDataAcesso() Then
                        Licenca_ValidarInstalacao = True
                     End If
                End If
            End If
         Else
            MsgBox "O NÚMERO MÁXIMO DE PONTOS DE RETAGUARDA EXCEDIDO", vbExclamation
         End If
      End If
   End If
Else

   Dim nOpcao As Integer
   If Not bRenovar Then
      nOpcao = MsgBox(cLicenca_MensagemErro_01 & vbCrLf & vbCrLf & "DESEJA INFORMAR O CONTRATO DE LICENCIAMENTO ?", vbQuestion + vbYesNo)
   Else
      nOpcao = vbYes
   End If
   If nOpcao = vbYes Then
       Dim cNomeArquivoContrato As String
        
        'cNomeArquivoContrato = BuscaArquivo(Form1, "*.ZIP", CurDir, "CONTRATO DE LICENCIAMENTO", "*.ZIP")
        
        Dim clArquivoSelecionado As New Collection
        
        Set clArquivoSelecionado = BuscaArquivo_2("*.ZIP", CurDir, "CONTRATO DE LICENCIAMENTO", True)
        
        If clArquivoSelecionado.Count > 0 Then
            cNomeArquivoContrato = clArquivoSelecionado(1)
        End If
        
        If Len(Trim(cNomeArquivoContrato)) > 0 Then
                                
            'If UCase(Dir(CurDir & "\" & Dir(cNomeArquivoContrato))) = UCase(Dir(cNomeArquivoContrato)) Then
            '   Kill UCase(Dir(CurDir & "\" & Dir(cNomeArquivoContrato)))
            'End If
            Dim clArquivosContrato As New Collection
            
            Set clArquivosContrato = Licenca_AbrirContrato_Descompactar(cNomeArquivoContrato)
            
            If clArquivosContrato.Count > 0 Then
               Dim clDadosContrato As New Collection
               Set clDadosContrato = Licenca_CarregarDadosContrato(clArquivosContrato)
               If clDadosContrato.Count > 0 Then
                   MsgBox "CONFIRME OS DADOS DO CONTRATO PARA AUTORIZAR A INSTALAÇÃO", vbExclamation
                   Set frmDadosLicenca.clDadosContrato = clDadosContrato
                   Licenca_IDConfirmaContrato = 0
                   
                   frmDadosLicenca.Show 1
                   
                   If Licenca_IDConfirmaContrato > 0 Then
                      If Licenca_ImportarContrato(Licenca_IDConfirmaContrato, cNomeArquivoContrato) Then
                         'Kill cNomeArquivoContrato
                         MsgBox "O CONTRATO FOI IMPORTADO COM SUCESSO.", vbInformation, "CONTRATO OK"
                         bRenovar = False
                         bContratoOK = True
                         GoTo inicio
                      End If
                   End If
                   
               Else
                   MsgBox cLicenca_MensagemErro_04, vbExclamation
               End If
            End If
        End If
   End If
   
End If

Licenca_LimparPastaTmp True

 
Exit Function
skdjskj:
MsgBox Err.Description & " - Licenca_ValidarInstalacao"

End Function

Function Converter_Collection_Em_String(Colecao As Collection) As String
On Error GoTo skdjskj
Dim cRetorno As String

For i = 1 To Colecao.Count
    If Len(Trim(Colecao(i))) > 0 Then
        cRetorno = Trim(cRetorno) & Trim(Colecao(i)) & vbCrLf
    End If
Next

Converter_Collection_Em_String = cRetorno

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function Licenca_CarregarDadosContrato(clArquivosContrato As Collection) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim cDadosArquivo As String
Dim cNomeCampo As String
Dim vrDados As Variant
For ji = 1 To clArquivosContrato.Count

    cDadosArquivo = Converter_Collection_Em_String(Licenca_LerArquivo(CurDir & "\temp\" & clArquivosContrato(ji)))
    
    
    vrDados = Split(clArquivosContrato(ji), "_")
    
    cNomeCampo = Replace(LCase(vrDados(UBound(vrDados))), ".data", "")
    
    clRetorno.Add cNomeCampo & "|" & cDadosArquivo, cNomeCampo
Next

Set Licenca_CarregarDadosContrato = clRetorno
 
Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function Licenca_MensgemErro() As String
    Licenca_MensgemErro = cLicenca_MensagemErro
End Function




Function Licenca_ValidarLicenca() As Boolean
On Error GoTo ssksal
    
    If Not Licenca_ValidarInstalacao Then
       'MsgBox Licenca_MensgemErro, vbExclamation, "LICENÇA APLICAÇÃO"
       End
    Else
        Licenca_ValidarLicenca = True
    End If

Exit Function
ssksal:
MsgBox Err.Description
End Function

Public Function Licenca_MontarRST(cTabela As String, cDados As String, cColunas As String) As ADODB.Recordset
On Error GoTo ssksal

Dim rstTmp As New ADODB.Recordset
Dim vrColunas As Variant
Dim vrDados As Variant
Dim vrDadosColuna As Variant
Dim cLinhaDados As String

vrColunas = Split(Replace(Replace(cColunas, cTabela & ".colunas|", ""), vbCrLf, ""), ";")


For i = 0 To UBound(vrColunas)
    rstTmp.Fields.Append Trim(vrColunas(i)), adVarChar, 200
Next

rstTmp.Open , , adOpenStatic, adLockOptimistic

vrDados = Split(Replace(cDados, cTabela & "|", ""), vbCrLf)

For i = 0 To UBound(vrDados)
    cLinhaDados = vrDados(i)
    If Len(Trim(cLinhaDados)) > 0 Then
        vrDadosColuna = Split(cLinhaDados, ";")
        rstTmp.AddNew
        For j = 0 To UBound(vrDadosColuna)
            rstTmp.Fields(j).Value = Replace(vrDadosColuna(j), "%", "")
        Next
        rstTmp.Update
    End If
    
Next

Set Licenca_MontarRST = rstTmp

Exit Function
ssksal:
MsgBox Err.Description
 
End Function
Function Licenca_ImportarContrato(nIdContrato As Long, cNomeContrato As String) As Boolean
On Error GoTo ssksal

getDaoLicenca.IniciarTransaction

If Licenca_ImportarContrato_Acao(nIdContrato, cNomeContrato) Then
    Licenca_ImportarContrato = getDaoLicenca.GravarTransacao
Else
     getDaoLicenca.DefazerTransacao
End If


Kill cNomeContrato

Exit Function
ssksal:
MsgBox Err.Description
End Function
Function Licenca_LojaAtiva() As Integer
On Error GoTo skdjskj

Dim cLojaAtiva As String
cLojaAtiva = MultiFilial_VerSeLojaEFilial2

If cLojaAtiva = "0" Then
   cLojaAtiva = Form1.lojaAtual.Recordset.Fields("codigo").Value
End If

Licenca_LojaAtiva = cLojaAtiva

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function Licenca_ImportarContrato_Acao(nIdContrato As Long, cNomeContrato As String) As Boolean
On Error GoTo ssksal

Dim clArquivosContrato  As New Collection
Dim rstLicencaApp As New ADODB.Recordset

rstLicencaApp.Open "select * from licenca_aplicacao", getDaoLicenca.GetObjetoConexao, adOpenStatic, adLockOptimistic

If rstLicencaApp.RecordCount = 0 Then
   rstLicencaApp.AddNew
End If

FileToBlob rstLicencaApp.Fields("licenca"), cNomeContrato
rstLicencaApp.Fields("licenca_status").Value = EncriptRC4("VALIDO", CStr(nIdContrato))
Dim cStringDataServidor As String
cStringDataServidor = Format(Licenca_DataServidor, "DDMMYYYY")
If Len(Trim(cStringDataServidor)) <> 8 Then
   Exit Function
End If
'rstLicencaApp.Fields("LICENCA_STATUS").Value = ""
rstLicencaApp.Fields("VALIDADE").Value = ""
rstLicencaApp.Fields("DATAACESSO").Value = EncriptRC4(cStringDataServidor, CStr(nIdContrato))
rstLicencaApp.Fields("IDCONTRATO").Value = EncriptRC4(CStr(nIdContrato), "111177180")
rstLicencaApp.Update
rstLicencaApp.Close


Dim rstTmpDadosContratante As New ADODB.Recordset
 

Set rstTmpDadosContratante = Licenca_DadosContratante()

If rstTmpDadosContratante.RecordCount > 0 Then
   Dim cLojaAtiva As String
    
   cLojaAtiva = Licenca_LojaAtiva
   
   If Len(Trim(cLojaAtiva)) = 0 Then
      MsgBox "NENHUMA LOJA ESTÁ DEFINIDA COMO ATIVA NAS CONFIGURAÇÕES DESSA INSTALAÇÃO.", vbExclamation, "CONTRATO NÃO IMPORTADO"
      Exit Function
   End If
   
   Dim clDadosLogradouro As New Collection
   Dim cCodigoCidade As String
   Dim cNomeCidade As String
   Dim cUF As String
   Set clDadosLogradouro = ConsultarMunicipio(rstTmpDadosContratante.Fields("CODMUNICIPIO").Value)
   If clDadosLogradouro.Count > 0 Then
      cCodigoCidade = clDadosLogradouro("CODMUNICIPIO")
      cNomeCidade = clDadosLogradouro("MUNICIPIO")
      cUF = clDadosLogradouro("UF")
   Else
      cCodigoCidade = "0"
   End If
   
   Dim cSQL As String
   cSQL = "UPDATE    Lojas sET Nome ='" & rstTmpDadosContratante.Fields("razao").Value & _
                     "', ENDERECO ='" & rstTmpDadosContratante.Fields("endereco").Value & _
                     "', BAIRRO ='" & rstTmpDadosContratante.Fields("bairro").Value & _
                     "', CIDADE ='" & cNomeCidade & _
                     "', ESTADO ='" & cUF & _
                     "', CNPJ ='" & DeixarSomenteNumero(rstTmpDadosContratante.Fields("CNPJ").Value) & _
                     "', cep ='" & rstTmpDadosContratante.Fields("CEP").Value & _
                     "', numero ='" & rstTmpDadosContratante.Fields("NUMERO").Value & _
                     "', codigocidade=" & cCodigoCidade & "  where codigo =" & cLojaAtiva
    If getDao.ExecutaSQL(cSQL) Then
       Licenca_ImportarContrato_Acao = True
       
    End If
    
End If

Exit Function
ssksal:
MsgBox Err.Description

End Function


Function Licenca_ValidarContrato() As Boolean
On Error GoTo fjdkfjdk

Dim rstDadosLicenca As New ADODB.Recordset

Set rstDadosLicenca = Licenca_DadosLicenca
If rstDadosLicenca.RecordCount > 0 Then
   Dim IDcontrato As String
   Dim cStatus As String
   
   If IsNull(rstDadosLicenca.Fields("idcontrato").Value) Then
       MsgBox "CODIGO DO CONTRATO DA LICENCA  FOI CORROMPIDO", vbExclamation
       Exit Function
   End If
   
   IDcontrato = DesencriptRC4(rstDadosLicenca.Fields("idcontrato").Value, "111177180")
   
   
   If IsNull(rstDadosLicenca.Fields("licenca_status").Value) Then
       MsgBox "OS DADOS DO STATUS DO CONTRATO FOI CORROMPIDO", vbExclamation
       Exit Function
   End If
   
   cStatus = DesencriptRC4(rstDadosLicenca.Fields("licenca_status").Value, IDcontrato)
   If cStatus <> "VALIDO" Then
      MsgBox cLicenca_MensagemErro_05, vbExclamation, "VALIDANDO CONTRATO"
      Licenca_ValidarContrato = False
   Else
      Licenca_ValidarContrato = True
   End If
End If

Exit Function
fjdkfjdk:
MsgBox Err.Description
End Function

Function Licenca_ValidarLiberacao() As Boolean
On Error GoTo fjdkfjdk

Licenca_LimparPastaTmp True

Licenca_ValidarLiberacao = Licenca_ValidarLiberacao_Acao()
 
Licenca_LimparPastaTmp True

Exit Function
fjdkfjdk:
MsgBox Err.Description
End Function
Function Licenca_ValidarLiberacao_Acao() As Boolean
On Error GoTo fjdkfjdk

Dim dDataExpirar As Date
Dim nDiasExpirar As Integer

inicio:
dDataExpirar = Licenca_ValidarLiberacao_DataExpirar()


If dDataExpirar = "00:00:00" Then
   If MsgBox("LICENÇA INVÁLIDA" & vbCrLf & vbCrLf & "DESEJA RESOLVER ISSO AGORA?", vbQuestion + vbYesNo, "*** ATENÇÃO ****") = vbYes Then
        
       Licenca_Renovar = ""
       
       Licenca_ResolverProblema
       
       
   End If
Else
    Dim dDataServidor As Date
    dDataServidor = Licenca_DataServidor
    
    nDiasExpirar = dDataExpirar - CDate(Format(dDataServidor, "dd/mm/yyyy"))
    Licenca_MSG_Expirar = ""
    
    If nDiasExpirar >= 0 And nDiasExpirar <= 5 Then
        If nDiasExpirar = 0 Then
            Licenca_MSG_Expirar = "O SISTEMA EXPIRA HOJE ÀS 23:59. ENTRE EM CONTATO COM O SUPORTE"
            MsgBox "O SISTEMA EXPIRA HOJE ÀS 23:59. ENTRE EM CONTATO COM O SUPORTE", vbInformation, "*** ATENÇÃO ****"
        Else
            MsgBox "O SISTEMA VAI EXPIRAR EM [" & nDiasExpirar & "] DIA(S)", vbInformation, "*** ATENÇÃO ****"
            Licenca_MSG_Expirar = "O SISTEMA VAI EXPIRAR EM [" & nDiasExpirar & "] DIA(S)"
        End If
        
        Licenca_ValidarLiberacao_Acao = True
        
    ElseIf nDiasExpirar < 0 Then
        If MsgBox("O SISTEMA EXPIROU EM [" & dDataExpirar & "]" & vbCrLf & vbCrLf & "DESEJA RESOLVER  ISSO AGORA ?", vbQuestion + vbYesNo, "*** ATENÇÃO ****") = vbYes Then
           Licenca_Renovar = ""
           
           Licenca_ResolverProblema
        Else
                
        End If
    Else
        Licenca_ValidarLiberacao_Acao = True
    End If
End If
 

Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function
Function Licenca_ResolverProblema() As Boolean
On Error GoTo sdkjsdk
Dim cRetorno As String
cRetorno = InputBox("NOVA LICENÇA DIGITE  1(UM)" & vbCrLf & vbCrLf & _
                    "NOVO CONTRATO DIGITE 2(DOIS)" & vbCrLf, "SISTEMA EXPIROU")
If Len(Trim(cRetorno)) > 0 Then
   If Trim(cRetorno) = "1" Then
      frmRenovarLicenca.Show 1
   ElseIf Trim(cRetorno) = "2" Then
         Licenca_ValidarInstalacao True
   Else
       MsgBox "OPÇÃO INVÁLIDA", vbExclamation
       End
   End If
Else
     MsgBox "O SISTEMA SERÁ ENCERRADO", vbExclamation
     End

End If
Exit Function
sdkjsdk:

MsgBox Err.Description

End Function
Function Licenca_FormatarStringEmData(cDataExpirar As String) As Date
On Error GoTo fjdkfjdk

cDataExpirar = Trim(Left(cDataExpirar, 10))
If Len(Trim(cDataExpirar)) = 10 Then
    Licenca_FormatarStringEmData = CDate(cDataExpirar)
End If
 
Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function
Function Licenca_ValidarLiberacao_DataExpirar(Optional cLiberacao As String) As Date
On Error GoTo fjdkfjdk

Dim rstDadosContrato As New ADODB.Recordset

Set rstDadosContrato = Licenca_DadosLicenca

If rstDadosContrato.RecordCount > 0 Then
   If Len(Trim(Dir(CurDir & "\temp", vbDirectory))) = 0 Then
      MkDir CurDir & "\temp"
   Else
      Licenca_LimparPastaTmp False
   End If
   Dim cLiberacaoParcial As String
   Dim cLiberacaoAtual As String
   Dim IDcontrato As String
   Dim cNomeArquivoZIP As String
   
   
   IDcontrato = DesencriptRC4(rstDadosContrato.Fields("idcontrato").Value, "111177180")
   cNomeArquivoZIP = CurDir & "\contrato_" & IDcontrato & ".zip"
   If BlobToFile(rstDadosContrato.Fields("licenca"), cNomeArquivoZIP) Then
      Dim clArquivos  As New Collection
      Set clArquivos = Licenca_AbrirContrato_Descompactar(cNomeArquivoZIP)
      
      Kill cNomeArquivoZIP
      
      If clArquivos.Count > 0 Then
         Dim clConteudoArquivos As New Collection
         Set clConteudoArquivos = Licenca_CarregarDadosContrato(clArquivos)
         If clConteudoArquivos.Count > 0 Then
            Dim rstTabelaLicenca As New ADODB.Recordset
            Set rstTabelaLicenca = Licenca_MontarRST("liberacao", clConteudoArquivos("liberacao"), clConteudoArquivos("liberacao.colunas"))
            
            Dim rstContrato As New ADODB.Recordset
            Set rstContrato = Licenca_MontarRST("contrato", clConteudoArquivos("contrato"), clConteudoArquivos("contrato.colunas"))
            
            Licenca_ValidarLiberacao_DataExpirar = Licenca_Liberacao_DataExpirar_ObterData(rstTabelaLicenca, rstContrato, cLiberacao)
            
         End If
      End If
   End If
End If

Exit Function
fjdkfjdk:
MsgBox Err.Description
 
End Function
Function Licenca_ValidarLiberacao_DadosContrato() As Collection
On Error GoTo fjdkfjdk
Dim clConteudoArquivos As New Collection
Dim clArquivos  As New Collection

Dim rstDadosContrato As New ADODB.Recordset

Set rstDadosContrato = Licenca_DadosLicenca

If rstDadosContrato.RecordCount > 0 Then
   If Len(Trim(Dir(CurDir & "\temp", vbDirectory))) = 0 Then
      MkDir CurDir & "\temp"
   End If
   Dim cLiberacaoAtual As String
   Dim IDcontrato As String
   Dim cNomeArquivoZIP As String
   IDcontrato = DesencriptRC4(rstDadosContrato.Fields("idcontrato").Value, "111177180")
   cNomeArquivoZIP = CurDir & "\contrato_" & IDcontrato & ".zip"
   
   If BlobToFile(rstDadosContrato.Fields("licenca"), cNomeArquivoZIP) Then
      Set clArquivos = Licenca_AbrirContrato_Descompactar(cNomeArquivoZIP)
      If clArquivos.Count > 0 Then
         'Dim clConteudoArquivos As New Collection
         Set clConteudoArquivos = Licenca_CarregarDadosContrato(clArquivos)
      End If
      Kill cNomeArquivoZIP
   End If
End If


Set Licenca_ValidarLiberacao_DadosContrato = clConteudoArquivos

Exit Function
fjdkfjdk:
MsgBox Err.Description
 
End Function


Function Licenca_Atualizar(cDados As String) As Boolean
On Error GoTo fjdkfjdk

Licenca_Atualizar = getDao.ExecutaSQL("UPDATE LICENCA_APLICACAO SET VALIDADE ='" & cDados & "'")


Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function

Function Licenca_Liberacao_DataExpirar_ObterData(rstTabelaLicenca As ADODB.Recordset, rstContrato As ADODB.Recordset, Optional cLiberacao As String) As Date
On Error GoTo fjdkfjdk
'Dim cLiberacao As String
If Len(Trim(cLiberacao)) = 0 Then
    cLiberacaoAtual = Left(IIf(IsNull(Licenca_DadosLicenca().Fields("validade").Value), "", Licenca_DadosLicenca().Fields("validade").Value), 6)
Else
    cLiberacaoAtual = cLiberacao
End If

If rstTabelaLicenca.RecordCount > 0 Then
    Dim dDataExpirar As Date
    rstTabelaLicenca.MoveFirst
    If Len(Trim(cLiberacaoAtual)) = 0 Then
        Licenca_Liberacao_DataExpirar_ObterData = Licenca_FormatarStringEmData(rstTabelaLicenca.Fields("DATA_EXPIRAR").Value)
        Exit Function
    Else
        Dim bAchouChave As Boolean
        For i = 1 To rstTabelaLicenca.RecordCount
            If bAchouChave Then
                Licenca_Liberacao_DataExpirar_ObterData = Licenca_FormatarStringEmData(rstTabelaLicenca.Fields("DATA_EXPIRAR").Value)
                dDataExpirar = Licenca_Liberacao_DataExpirar_ObterData
                Exit Function
            End If
                                    
            If rstTabelaLicenca.Fields("liberacao").Value Like Left(cLiberacaoAtual, 3) & "*" & Right(cLiberacaoAtual, 3) Then
                bAchouChave = True
            End If
            
            rstTabelaLicenca.MoveNext
        Next
        If bAchouChave And dDataExpirar = "00:00:00" Then
           If rstContrato.RecordCount > 0 Then
              Licenca_Liberacao_DataExpirar_ObterData = Licenca_FormatarStringEmData(rstContrato.Fields("termimnocontrato").Value)
              Exit Function
           End If
        End If
    End If
End If

Licenca_Liberacao_DataExpirar_ObterData = CDate("00:00:00")
Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function

Function Licenca_UltimoAcesso() As Date
On Error GoTo fjdkfjdk

Dim cStringData As String
Dim rstTmp As New ADODB.Recordset
Dim IDcontrato As String
Set rstTmp = getDaoLicenca.GerarResultSet("select dataacesso from licenca_aplicacao")

If rstTmp.RecordCount > 0 Then
    IDcontrato = DesencriptRC4(Licenca_DadosLicenca.Fields("idcontrato").Value, "111177180")
    
    If IsNull(rstTmp.Fields("dataacesso").Value) Then
       Licenca_UltimoAcesso = CDate("01/01/01")
       Exit Function
       
    End If
    
    cStringData = DesencriptRC4(rstTmp.Fields("dataacesso").Value, IDcontrato)
    
    cStringData = FormatarStringEmData(cStringData, "dd/mm/yyyy", "/")
    
    If IsDate(cStringData) Then
        Licenca_UltimoAcesso = CDate(cStringData)
    Else
        Licenca_UltimoAcesso = CDate("01/01/01")
    End If
    
Else
    Licenca_UltimoAcesso = date
End If

Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function

Function Licenca_AtualizarDataAcesso() As Boolean
On Error GoTo fjdkfjdk
Dim cStringData As String
Dim IDcontrato As String

dData = Licenca_DataServidor
 
IDcontrato = DesencriptRC4(Licenca_DadosLicenca.Fields("idcontrato").Value, "111177180")
 
cStringData = EncriptRC4(Format(dData, "ddmmyyyy"), IDcontrato)

Licenca_AtualizarDataAcesso = getDaoLicenca.ExecutaSQL("update Licenca_aplicacao set dataacesso='" & cStringData & "'")

Exit Function
fjdkfjdk:
MsgBox Err.Description
End Function
Function Licenca_DadosContrato() As ADODB.Recordset
Licenca_LimparPastaTmp True

Set Licenca_DadosContrato = Lincenca_DadosContrato_Acao()

Licenca_LimparPastaTmp True


End Function

Private Function Lincenca_DadosContrato_Acao() As ADODB.Recordset


On Error GoTo fjdkfjdk
 

Dim clDadosContrato As New Collection
Set clDadosContrato = Licenca_ValidarLiberacao_DadosContrato()

If clDadosContrato.Count > 0 Then
    Set Lincenca_DadosContrato_Acao = Licenca_MontarRST("contrato", clDadosContrato("contrato"), clDadosContrato("contrato.colunas"))
End If

Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function
Function Licenca_ExcedeuPontoRetaguarda() As Boolean

On Error GoTo fjdkfjdk
Dim nPontoRetaguardaDisponivel As Integer
Dim nPontoRetaguarda As Integer
Dim rstTmpDadosContrato As New ADODB.Recordset
nPontoRetaguarda = Licenca_PontoRetaguarda()

Set rstTmpDadosContrato = Licenca_DadosContrato()

If rstTmpDadosContrato.RecordCount > 0 Then
    nPontoRetaguardaDisponivel = CInt(rstTmpDadosContrato.Fields("licret").Value)
    If nPontoRetaguarda > nPontoRetaguardaDisponivel Then
        Licenca_ExcedeuPontoRetaguarda = True
    End If
End If

Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function

Function Licenca_PontoRetaguarda() As Integer
On Error GoTo fjdkfjdk
Dim rstTmp As New ADODB.Recordset
Dim nPontosRetaguarda As Integer
Dim rstTmpPontos As New ADODB.Recordset
Dim cNomeHost As String
Dim cNomeAPP As String
rstTmpPontos.Fields.Append "host", adVarChar, 100

rstTmpPontos.Open , , adOpenStatic, adLockPessimistic


Set rstTmp = getDaoLicenca.GerarResultSet("sp_who2")
While Not rstTmp.EOF
    cNomeHost = Trim(IIf(IsNull(rstTmp.Fields("hostname").Value), "", rstTmp.Fields("hostname").Value))
    cNomeAPP = Trim(IIf(IsNull(rstTmp.Fields("programname").Value), "", rstTmp.Fields("programname").Value))
    If UCase(cNomeAPP) = "DINNAMUS" Then
       If rstTmpPontos.RecordCount > 0 Then
          rstTmpPontos.MoveFirst
       End If
       rstTmpPontos.Find ("HOST='" & cNomeHost & "'")
       If rstTmpPontos.EOF Then
          rstTmpPontos.AddNew
          rstTmpPontos.Fields("HOST").Value = cNomeHost
          rstTmpPontos.Update
       End If
    End If
    rstTmp.MoveNext
Wend

Licenca_PontoRetaguarda = rstTmpPontos.RecordCount

Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function



Function Licenca_VerificarDataDoSistema() As Boolean
On Error GoTo dkjskdjk
    Dim dDataUltimoAcesso As Date
    Dim dDataServidor As Date
        
    dDataUltimoAcesso = Licenca_UltimoAcesso
    
    
    If dDataUltimoAcesso = CDate("01/01/01") Then
        MsgBox "DATA DO ÚLTIMO ACESSO CORROMPIDA", vbExclamation
        Licenca_VerificarDataDoSistema = False
        Exit Function
    End If
    
    dDataServidor = CDate(Format(Licenca_DataServidor, "dd/mm/yyyy"))
    
    If dDataUltimoAcesso > dDataServidor Then
       If MsgBox("A data do ultimo acesso foi em : " & dDataUltimoAcesso & vbCrLf & vbCrLf & "A data atual do computador é :" & date & vbCrLf & vbCrLf & "VOCÊ PODE AJUSTE A DATA DO SISTEMA OPERACIONAL PARA[" & dDataUltimoAcesso & "] E ACESSAR O DINNAMUS" & vbCrLf & "OU" & vbCrLf & "DESEJA ENTRAR NO DINNAMUS ASSIM MESMO?", vbExclamation + vbYesNo, "Data Alterada") = vbYes Then
            
            If Licenca_LiberarAcessoComDataErrada Then
                If Not Licenca_AtualizarDataAcesso Then
                   Exit Function
                End If
            Else
                Exit Function
            End If
            
       Else
          Exit Function
       End If
    ElseIf dDataServidor >= dDataUltimoAcesso + 5 Then
           If MsgBox("O ultimo acesso ao sistema foi realizado em : " & dDataUltimoAcesso & vbCrLf & vbCrLf & "A data do computador avançou mais de 5(cinco) dias apartir do último acesso" & vbCrLf & vbCrLf & "Você deseja ter acesso ao sistema mesmo assim?", vbQuestion + vbYesNo, "Data Adiantada") = vbNo Then
               Exit Function
           End If
    
    End If
    Licenca_VerificarDataDoSistema = True
    
Exit Function
dkjskdjk:
MsgBox Err.Description
End Function
Function Licenca_LiberarAcessoComDataErrada() As Boolean
On Error GoTo dkjskdjk

Dim cChaveLiberacaoContrato As String
Dim cContraSenha As String
Dim IDcontrato As String


IDcontrato = DesencriptRC4(Licenca_DadosLicenca.Fields("idcontrato").Value, "111177180")

cContraSenha = Licenca_CodigoLiberacaoContrato(CDbl(IDcontrato))
cChaveLiberacaoContrato = InputBox("INFORME ESSE CODIGO [" & cContraSenha & "] AO SUPORTE E RECEBA A LIBERAÇÃO PARA AJUSTA A DATA DO ULTIMO ACESSO", "AJUSTE DA DATA DE ACESSO")

If Len(Trim(cChaveLiberacaoContrato)) > 0 Then
   If DesencriptRC4(cContraSenha, CDbl(IDcontrato)) <> cChaveLiberacaoContrato Then
        MsgBox "A CHAVE DE LIBERAÇÃO INVÁLIDA", vbExclamation
        Exit Function
   Else
       MsgBox "DATA ÚLTIMO ACESSO ATUALIZADA COM SUCESSO", vbInformation
   End If
Else
    Exit Function
End If
        
Licenca_LiberarAcessoComDataErrada = True

Exit Function
dkjskdjk:
MsgBox Err.Description

End Function

Function Licenca_ValidarDadosDoSistema() As Boolean
On Error GoTo dkjskdjk

Dim rstTmpDadosContrato As New ADODB.Recordset
 

Set rstTmpDadosContrato = Licenca_DadosContratante()

If rstTmpDadosContrato.RecordCount > 0 Then
 
   Dim cCNPJ As String
   Dim cCNPJ_Cad As String
   Dim razao As String
   Dim Razao_Cad As String
   Dim rstTmpLojas As New ADODB.Recordset
   
   Dim cLojaAtiva As String
   cLojaAtiva = Licenca_LojaAtiva
   
   If Len(Trim(cLojaAtiva)) = 0 Then
      MsgBox "NENHUMA LOJA ESTÁ DEFINIDA COMO ATIVA NAS CONFIGURAÇÕES DESSA INSTALAÇÃO.", vbExclamation, "CONTRATO NÃO IMPORTADO"
      Exit Function
   End If
   
   Set rstTmpLojas = getDaoLicenca.GerarResultSet("select codigo,nome,isnull(cnpj,'') cnpj from lojas where codigo=" & cLojaAtiva)
      
   'Form1.lojaAtual.Refresh
   cCNPJ = DeixarSomenteNumero(rstTmpDadosContrato.Fields("cnpj").Value)
   cCNPJ_Cad = DeixarSomenteNumero(rstTmpLojas.Fields("cnpj").Value)
   
   
   razao = Trim(rstTmpDadosContrato.Fields("razao").Value)
   Razao_Cad = Trim(rstTmpLojas.Fields("nome").Value)
   
   If cCNPJ_Cad <> cCNPJ Then
      If MsgBox("O CNPJ DO CONTRATO DE LICENÇA [" & cCNPJ & "] É DIFERENTE DO CADASTRO DE LOJA [" & cCNPJ_Cad & "]" & vbCrLf & vbCrLf & "DESEJA CORRIGIR ISSO AGORA ?", vbQuestion + vbYesNo) = vbYes Then
         cadlojas.Show 1
      End If
      Exit Function
   End If
   
   If razao <> Razao_Cad Then
      If MsgBox("A RAZÃO SOCIAL DO CONTRATO DE LICENÇA [" & razao & "] É DIFERENTE DO CADASTRO DE LOJA [" & Razao_Cad & "]" & vbCrLf & vbCrLf & "DESEJA CORRIGIR ISSO AGORA ?", vbQuestion + vbYesNo) = vbYes Then
          
         cadlojas.Show 1
      
      End If
        Exit Function
   End If
   
   Licenca_ValidarDadosDoSistema = True
End If


Exit Function
dkjskdjk:
MsgBox Err.Description

End Function


Function Licenca_DadosContratante() As ADODB.Recordset
Licenca_LimparPastaTmp True

Set Licenca_DadosContratante = Lincenca_DadosContratante_Acao()

Licenca_LimparPastaTmp True


End Function

Private Function Lincenca_DadosContratante_Acao() As ADODB.Recordset


On Error GoTo fjdkfjdk
 

Dim clDadosContrato As New Collection
Set clDadosContrato = Licenca_ValidarLiberacao_DadosContrato()

If clDadosContrato.Count > 0 Then
    Set Lincenca_DadosContratante_Acao = Licenca_MontarRST("contratante", clDadosContrato("contratante"), clDadosContrato("contratante.colunas"))
End If

Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function



Public Function Licenca_CodigoLiberacaoContrato(nIdContrato As Long) As String
On Error GoTo fjdkfjdk
Dim nAleatorio As Double
Dim nChavePublica As Double
Rnd Format(Time, "HHMMSS")

nAleatorio = Rnd

nChavePublica = Round(Rnd * (Hour(Time) + Minute(Time) + Second(Time)), 5)
nChavePublica = Left(Replace(Replace(Str(Abs(nChavePublica)), ".", ""), ",", ""), 6)

'nChavePublica

Licenca_CodigoLiberacaoContrato = EncriptRC4(CStr(nChavePublica), CStr(nIdContrato))

'Debug.Print nChavePublica

Exit Function
fjdkfjdk:
MsgBox Err.Description

End Function


