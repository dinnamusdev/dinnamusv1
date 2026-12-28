Attribute VB_Name = "Funcoes"
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" _
       (ByVal hWnd1 As Long, ByVal hWnd2 As Long, ByVal lpsz1 As String, _
       ByVal lpsz2 As String) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
       (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, _
       lParam As Any) As Long

Private Const EM_SETREADONLY = &HCF



Private cnTmp As New ADODB.Connection
Private dDao As DAO_DinnamuS.conexao
Public bCancelouTrocoNota As Boolean
Public NomeMaquina As String
Public NomeServidorAtivo As String
Public SenhaAtiva As String
Public UsuarioAtivo As String
Public BancoAtivo As String

Public cNomeLojaAtualBancoDinnamus  As String
Public cBancoDinnamus As String
Public nLojaAtualBancoDinnamus As Integer
Public cIdDigital_Biometria As String
Public cCodigoCliente_Biometria As String
Public cNomeCliente_Biometria As String

Public bInstalacaoValida As Boolean
Public ativacao As Integer
Public UsuarioCaixa As Boolean
Public CodUsuarioCaixa As Long
Public CodUsuarioCaixaVenda As Long
Private Const nBUFFER As Long = 1024
Public Sub SetReadOnly(ByRef ObjX As Object, ObjBool As Boolean)
   Dim hwndEdit As Long
   ' Get edit field handle
   hwndEdit = FindWindowEx(ObjX.hWnd, 0&, vbNullString, vbNullString)
   If hwndEdit <> 0 Then
       ' Set or remove the ReadOnly flag (ES_ReadOnly)
       SendMessage hwndEdit, EM_SETREADONLY, ObjBool, 0&
   End If
End Sub



Public Function tiraVirgula2(cTexto As String) As String
         cTextoNovo = Trim(cTexto)
         cTextoSemVirgula = ""
         For i = 1 To Len(cTextoNovo)
             cLetra = Mid(cTextoNovo, i, 1)
             If cLetra <> "," And cLetra <> "." Then
                cTextoSemVirgula = cTextoSemVirgula + cLetra
             End If
         Next
         tiraVirgula2 = cTextoSemVirgula
End Function
Sub FileToBlob(fld As ADODB.Field, Filename As String, _
    Optional ChunkSize As Long = 8192)
    On Error GoTo skjdskjdk
    
    Dim FNum As Integer, BytesLeft As Long, bytes As Long
    Dim Tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    'If (fld.Attributes And adFldlong) = 0 Then
    '    Err.Raise 1001, , "Field doesn't support the GetChunk method."
    'End If
    ' Open the file; raise an error if the file doesn't exist.
    If Dir$(Filename) = "" Then Err.Raise 53, , "File not found"
    
    FNum = FreeFile
    Open Filename For Binary As FNum
    ' Read the file in chunks, and append data to the field.
    BytesLeft = LOF(FNum)
    Do While BytesLeft
        bytes = BytesLeft
        If bytes > ChunkSize Then bytes = ChunkSize
        ReDim Tmp(1 To bytes) As Byte
        Get #1, , Tmp
        fld.AppendChunk Tmp
        BytesLeft = BytesLeft - bytes
    Loop
    
    Close #FNum
Exit Sub
skjdskjdk:
MsgBox Err.Description
End Sub



'Ler os Valores dos parâmetros nas seções do arquivo ini
Function LeParametrosIni(Secao As String, Label As String) As String
  
   Const TamanhoParametro = 80
   Dim ParametroIni As String * TamanhoParametro
   Dim RetornoFuncao
   Dim Contador As Integer
   ParametroIni = ""
     
   RetornoFuncao = GetPrivateProfileString(Secao, Label, "-2", ParametroIni, TamanhoParametro, "BemaFI32.ini")
   RetornoFuncao = Mid(ParametroIni, 1, 2)
   If Val(RetornoFuncao) <> -2 Then
       Contador = 1
       Do
           Tst = Mid(ParametroIni, Contador, 1)
           If asc(Tst) <> 0 Then
               Contador = Contador + 1
           End If
       Loop While ((asc(Tst) <> 0) And (Contador < Len(ParametroIni)))
       RetornoFuncao = Mid(ParametroIni, 1, Contador)
   End If
   LeParametrosIni = RetornoFuncao
End Function

Public Sub CentralizaJanela(Form As Form)
    Form.Top = (Screen.Height - Form.Height) / 2
    Form.Left = (Screen.Width - Form.Width) / 2
End Sub

Public Function AnalisaStatusCheque(StatusCheque As Integer) As String
    Dim StringRetorno As String
    
    If (StatusCheque = 1) Then
        StringRetorno = "Impressora ok." & vbCr
    
    ElseIf (StatusCheque = 2) Then
        StringRetorno = "Cheque em impressão." & vbCr
    
    ElseIf (StatusCheque = 3) Then
        StringRetorno = "Cheque posicionado." & vbCr

    ElseIf (StatusCheque = 4) Then
        StringRetorno = "Aguardando o posicionamento do cheque." & vbCr
    
    End If
    
    AnalisaStatusCheque = StringRetorno

End Function

Public Sub DestacaTexto(Objeto As TextBox)
    Objeto.SelStart = 0
    Objeto.SelLength = Len(Objeto.Text)
End Sub

Function Padr(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padr = cTexto + Repli(cCar, nTam - Len(cTexto))

Exit Function
dfdjkfjd:
MsgBox Err.Description
 
End Function

Function PadC(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

PadC = Repli(cCar, nTam - Len(cTexto) / 2) + cTexto + Repli(cCar, nTam - Len(cTexto) / 2)

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function


Function Padl(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padl = Repli(cCar, nTam - Len(cTexto)) + cTexto

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function

Public Function Repli(ByVal cLetra As String, ByVal nVezes As Integer) As String
        cRetorno = ""
        For i = 1 To nVezes
        cRetorno = cRetorno & cLetra
        Next
        Repli = cRetorno
End Function

'pega posição de argumento, a partir da direita
Public Function Rat(ByVal vgAlvo As String, ByVal Pesq As String) As Integer
 Dim i As Integer, RetVal As Integer, _
     j As Integer, p As String                    'dimensiona
 RetVal = False                                   'prepara retorno falso
 j = Len(Pesq$)                                   'pega tamanho da string a pesquisar
 For i = Len(vgAlvo$) To 1 Step -1                'corre de trás para a frente
  p$ = Mid$(vgAlvo$, i, j)                        'para comparar...
  If p$ = Pesq$ Then                              'se achou,
   RetVal = i                                     'prepara para retornar posição
   Exit For                                       'sai do for...
  End If
 Next
 Rat = RetVal                                     'retorna posição
End Function

Function mensagem_Dinnamus(ByVal cMensagem As String, ByVal nTempo As Integer, cTitulo As String, Optional ByVal cVIP As String) As Integer
On Error GoTo skjsdkj
Dim Form1 As Form
MensagemTEF.TITULO = cTitulo
MensagemTEF.mensagem = cMensagem
MensagemTEF.duracao = nTempo
If Not IsNull(cVIP) Then
   MensagemTEF.VIP = cVIP
End If

MensagemTEF.Show 1

Exit Function
skjsdkj:
MsgBox Err.Description
Resume Next

End Function
 

 

Public Sub SalvaImagensGrandes(f As ADODB.Field, File As String)
    Dim b()      As Byte
    Dim ff       As Long
    Dim i        As Long
    Dim FileLen  As Long
    Dim Blocks   As Long
    Dim LeftOver As Long

    On Error GoTo ErrHandler
    ff = FreeFile
    If Len(File) = 0 Then
        File = "temppic.bmp"
    End If
        
        Open File For Binary Access Read As ff

    FileLen = LOF(ff)
    Blocks = Int(FileLen / nBUFFER)
    LeftOver = FileLen Mod nBUFFER
    
    ReDim b(LeftOver)
    Get ff, , b()
    f.AppendChunk b()
  
    ReDim b(nBUFFER)
    For i = 1 To Blocks
        Get ff, , b()
        f.AppendChunk b()
    Next
    Close ff

Exit Sub
ErrHandler:
MsgBox "ERROR: " & Err.Description
End Sub
Function FormatarStringEmData(ByVal cString, cFormato As String, cSeperador As String) As String
On Error GoTo DKFJDKJ
 
Dim cRetorno As String
Dim vrPartes As Variant

vrPartes = Split(cFormato, cSeperador)

For i = 1 To UBound(vrPartes) + 1
    cRetorno = cRetorno & Mid(cString, IIf(Len(cRetorno) = 0, 1, Len(Replace(cRetorno, cSeperador, "")) + 1), Len(vrPartes(i - 1)))
    If i < UBound(vrPartes) + 1 Then
        cRetorno = cRetorno & cSeperador
    End If
Next



FormatarStringEmData = cRetorno
 
Exit Function
DKFJDKJ:
MsgBox Err.Description
End Function


Function FormatarNumero(ByVal cNumero) As String
On Error GoTo DKFJDKJ
 
    cNumeroNovo = cNumero
    If VarType(cNumeroNovo) <> vbString Then
       cNumeroNovo = CStr(cNumeroNovo)
    End If
    
    cNumeroNovo = Replace(cNumeroNovo, ",", ".")
    nPosPonto = Rat(cNumeroNovo, ".")
    
    nFaltaDecimal = (nPosPonto + 2) - Len(Trim(cNumeroNovo))
    cNumeroNovo = cNumeroNovo & IIf(nPosPonto = 0, ".00", Repli("0", nFaltaDecimal))
    
    FormatarNumero = cNumeroNovo

Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function
Function FormatarNumero2(ByVal cNumero) As String
On Error GoTo DKFJDKJ
 
    cNumeroNovo = cNumero
    If VarType(cNumeroNovo) <> vbString Then
       cNumeroNovo = CStr(cNumeroNovo)
    End If
    
    cNumeroNovo = Replace(cNumeroNovo, ",", ".")
    nPosPonto = Rat(cNumeroNovo, ".")
    
    nFaltaDecimal = (nPosPonto + 2) - Len(Trim(cNumeroNovo))
    cNumeroNovo = cNumeroNovo & IIf(nPosPonto = 0, ".00", Repli("0", nFaltaDecimal))
    
    FormatarNumero2 = Replace(cNumeroNovo, ".", ",")

Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function

Function Truncamento(ByVal cNumero As String) As String
On Error GoTo DKFJDKJ
    
    If IsNull(CDbl(Trim(cNumero))) = False Then
        Dim vPosicao, vNumeroDeCasas As Integer
        Dim vNumeroTratado As String
        Dim cDigitoDinheiro As String
        cDigitoDinheiro = Get_DigitoDinheiro
        cNumero = Replace(cNumero, ",", cDigitoDinheiro)
        cNumero = Replace(cNumero, ".", cDigitoDinheiro)
        
        vNumeroTratado = CStr(CDbl(Trim(cNumero)))
        vPosicao = InStr(vNumeroTratado, ".")
        If vPosicao = 0 Then
           vPosicao = InStr(vNumeroTratado, ",")
        End If
        If InStr(vNumeroTratado, ".") > 0 Or InStr(vNumeroTratado, ",") > 0 Then
            vNumeroDeCasas = Len(vNumeroTratado) - vPosicao
            If vNumeroDeCasas > 2 Then
                Truncamento = Left(vNumeroTratado, Len(vNumeroTratado) - (vNumeroDeCasas - 2))
            Else
                Truncamento = vNumeroTratado
            End If
        Else
            Truncamento = vNumeroTratado
        End If
    End If
    
Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function

Function GravaArquivoComConteudo(cNomeArquivo As String, cConteudo As String) As Boolean
On Error GoTo sdkjskdjk


nHdlArquivo = FreeFile

cNomeArquivo = Replace(cNomeArquivo, "\\", "\")

Open cNomeArquivo For Binary As #nHdlArquivo
Put #nHdlArquivo, , cConteudo
Close #nHdlArquivo

GravaArquivoComConteudo = True


Exit Function
sdkjskdjk:
Close #nHdlArquivo
MsgBox Err.Description
GravaArquivo = False

End Function

Function FormularioIdentificarUsuario() As Integer
On Error GoTo skdjsdkjsk
 

IdentificarUsuario.Show 1

FormularioIdentificarUsuario = IdentificarUsuario.nCodigoUsuario


Exit Function
skdjsdkjsk:
MsgBox Err.Description

End Function

Function GerarContraSenha() As String
On Error GoTo sdnksjk
Dim nContraSenha As Long
Randomize Second(Time)
nContraSenha = Int((4000 - 8000 + 1) * Rnd + 4000) + CDbl(Format(Time, "mmhh"))


GerarContraSenha = CStr(Oct(nContraSenha)) & " - " & CStr(nContraSenha) & " - " & CStr(Oct(nContraSenha + Oct(nContraSenha)))


Exit Function
sdnksjk:
MsgBox Err.Description
 
End Function

Function SenhaDeLiberacao(cContraSenha As String) As String
On Error GoTo dskjdskj

Dim vrLista As Variant
Dim nSenhaLiberacao As Integer
vrLista = Split(cContraSenha, "-")
For i = 0 To UBound(vrLista)
    nSenhaLiberacao = nSenhaLiberacao + Val(Left(Trim(vrLista(i)), 1))
Next
nSenhaLiberacao = nSenhaLiberacao * Right(vrLista(i - 1), 1)
SenhaDeLiberacao = nSenhaLiberacao
'SenhaDeLiberacao = 1 ' TIRA ISSO DAQUI PELO AMOR DE DEUS
Exit Function
dskjdskj:
MsgBox Err.Description

End Function
Function NomeComEspacos(cTexto As String, nTam As Integer)
        If Len(Trim(cTexto)) < nTam Then
             NomeComEspacos = cTexto & Space(nTam - Len(Trim(cTexto)))
        Else
             NomeComEspacos = cTexto
        End If
End Function
Function AlinhaNumero(cTexto As String, nTam As Integer)
        If Len(Trim(cTexto)) < nTam Then
             AlinhaNumero = Space(nTam - Len(Trim(cTexto))) & cTexto
        Else
             AlinhaNumero = cTexto
        End If
End Function


Public Function RedefineDefinirLogin(Optional cNomeBanco As String) As Boolean
On Error GoTo KJSKDJKS
Dim bRetorno As Boolean
Dim vrInfoRegra As Variant
Dim rstTmp As ADODB.Recordset
Dim bExistePerfil As Boolean
Dim bExisteUsuario As Boolean
If Len(Trim(cNomeBanco)) > 0 Then
   BancoAtivo = cNomeBanco
End If
vrInfoRegra = ConsultaDados(NomeServidorAtivo, "sp_helprolemember ", True, BancoAtivo)
Set rstTmp = vrInfoRegra(2)
With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
                If Trim(UCase(!dbrole)) = UCase("Usuario_DinnamuS") Then
                   bExistePerfil = True
                End If
                If Trim(UCase(!MemberName)) = UCase(UsuarioAtivo) Then
                   bExisteUsuario = True
                End If
                .MoveNext
                
       Wend
    Else
        Exit Function
    End If
End With
If Not bExistePerfil Then
    bRetorno = ExecutaComandoSQL(CStr(NomeServidorAtivo), "sp_addrole 'Usuario_DinnamuS'")
End If
If bExisteUsuario Then
    If vrInfoRegra(1) > 0 Then
       bRetorno = ExecutaComandoSQL(CStr(NomeServidorAtivo), "sp_revokedbaccess  '" & UsuarioAtivo & "'")
    End If
End If
bRetorno = ExecutaComandoSQL(CStr(NomeServidorAtivo), "sp_grantdbaccess '" & UsuarioAtivo & "'")

If Not ExecutaComandoSQL(CStr(NomeServidorAtivo), "sp_addrolemember 'Usuario_DinnamuS', '" & UsuarioAtivo & "'", False) Then Exit Function
    
If Not ExecutaComandoSQL(CStr(NomeServidorAtivo), "sp_addrolemember 'db_owner', '" & UsuarioAtivo & "'", False) Then Exit Function

If Not ExecutaComandoSQL(CStr(NomeServidorAtivo), "sp_addsrvrolemember '" & UsuarioAtivo & "', 'sysadmin'", False) Then Exit Function

If Not ExecutaComandoSQL(CStr(NomeServidorAtivo), "sp_addsrvrolemember '" & UsuarioAtivo & "', 'diskadmin'", False) Then Exit Function


DefinirLogin = True

Exit Function
KJSKDJKS:
MsgBox Err.Description
End Function

Public Function ConsultaDados(tsNomeDoServidor As String, vComandoSQL As String, vRetornaRS As Boolean, Optional cBanco As String) As Variant
Dim rs As New ADODB.Recordset
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
On Error GoTo Erro
    
    cmd.ActiveConnection = "Provider=SQLOLEDB.1;Persist Security Info=true; Initial Catalog=" & IIf(Len(Trim(cBanco)) = 0, "master", cBanco) & "; Data Source=" & NomeServidorAtivo & ";Password=" & SenhaAtiva & ";User ID=" & UsuarioAtivo
    cmd.CommandText = vComandoSQL
    If rs.State = 1 Then
        rs.Close
    End If
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rs.RecordCount > 0 Then
        ConsultaDados = Array(True, rs.RecordCount, IIf(vRetornaRS, rs, ""))
    Else
        ConsultaDados = Array(True, rs.RecordCount, "")
    End If
    If rs.State = 1 Then
        'rs.Close
    End If
    Exit Function

ResultadoVazio:
    ConsultaDados = Array(True, -1)

Exit Function
Erro:
If Err.Number <> -2147217900 Then
    MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Else
    GoTo ResultadoVazio
End If
Resume Next
ConsultaDados = Array(False)
End Function


Public Function ExecutaComandoSQL(tsNomeDoServidor As String, vComandoSQL As String, Optional bGereciarTrans As Boolean) As Boolean
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command

On Error GoTo Erro

    cmd.ActiveConnection = "Provider=SQLOLEDB.1;Persist Security Info=true; Initial Catalog=" & Trim(BancoAtivo) & "; Data Source=" & NomeServidorAtivo & ";Password=" & SenhaAtiva & ";User ID=" & UsuarioAtivo
    cmd.CommandText = vComandoSQL
    cmd.Execute
    ExecutaComandoSQL = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
ExecutaComandoSQL = False
End Function

Function GerarCodigoInternos() As Boolean
On Error GoTo skjskdjk
Dim cCodBarraInt As String
Dim dDaoDinn 'As New DAO_DinnamuS.Conexao
Dim rstItens As ADODB.Recordset
dDaoDinn.AbrirConexaoUniversal True
dDaoDinn.IniciarTransaction
Set rstItens = dDaoDinn.GerarResultSet("select chaveunica from itensgradeproduto")

With rstItens
     If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
            cCodBarraInt = "789" & Repli("0", 9 - Len(Trim(!ChaveUnica))) & Trim(Str(!ChaveUnica))
            cCodBarraInt = cCodBarraInt & Digito13(cCodBarraInt)
            dDaoDinn.ExecutaSQL ("update itensgradeproduto set codbarraint='" & cCodBarraInt & "' where chaveunica=" & !ChaveUnica)
            .MoveNext
            
         Wend
     End If
End With

If dDaoDinn.GetObjetoConexao.Errors.Count = 0 Then
   dDaoDinn.GravarTransacao
Else
   dDaoDinn.DefazerTransacao
End If


dDaoDinn.FechaConexaoUniversal , True

Exit Function
skjskdjk:
MsgBox Err.Description
End Function





Function Digito13(ByVal cCodigo As String) As String

On Error GoTo sdjksdjk
nTotal = 0
Multiplicapor = 1
For i = 1 To Len(cCodigo)
    cLetra = Mid(cCodigo, i, 1)
    nTotal = nTotal + (Val(cLetra) * Multiplicapor)
    If Multiplicapor = 1 Then
       Multiplicapor = 3
    Else
       Multiplicapor = 1
    End If
Next

nMultiploDeDez = (Int(nTotal / 10) + 1) * 10

If nTotal Mod 10 = 0 Then
   Digito13 = 0
Else
   Digito13 = nMultiploDeDez - nTotal
End If



Exit Function
sdjksdjk:
MsgBox Err.Description
Resume Next
End Function



Public Function CopiarRecordset(rstDadosCopias As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk

Dim pb As New PropertyBag

pb.WriteProperty "Copia", rstDadosCopias

Set CopiarRecordset = pb.ReadProperty("Copia")
   
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Public Function CarregarFotosCliente(dDaoDinnamuSFoto As DAO_DinnamuS.conexao, nCodigoCliente As Double, Optional nIDFotoAnterior As Long, Optional nLoja As Integer) As ADODB.Recordset
On Error GoTo skjskdj

Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoDinnamuSFoto.Gerar_ResultSet_Editaval("select top 1 Id,CodigoCliente,Foto from clientes_foto where CodigoCliente=" & nCodigoCliente & IIf(nIDFotoAnterior > 0, " id >=" & nIDFotoAnterior, ""), adOpenStatic, adLockPessimistic)

Set CarregarFotosCliente = rstTmp

Exit Function
skjskdj:
MsgBox Err.Description
End Function




Public Function PrepararArquivo()
Dim cConteudo, cNovaLinha, cNovoConteudo As String, vrDados As Variant
Dim nid As Integer
cConteudo = LerArquivo("H:\BANCOS_DINNAMUS\RIO JORDAO\produtos.txt")
vrDados = Split(cConteudo, vbLf & vbCr)

For i = 0 To UBound(vrDados) - 1
    If Len(Trim(vrDados(i))) > 3 Then
       
       cNovaLinha = Mid(vrDados(i), 1, 18) & ";" & Mid(vrDados(i), 19, Len(vrDados(i)) - 20)
       cNovoConteudo = cNovoConteudo & cNovaLinha & vbCrLf
       
    End If

Next



GravaArquivoComConteudo "H:\BANCOS_DINNAMUS\RIO JORDAO\produtos2.txt", cNovoConteudo

Debug.Print "fim"

End Function

Function RetornaCodigoPDV_Online(cTabela As String) As String
On Error GoTo skdjskj

Dim cRetorno As String

Dim nCodigoPDVOnline As Integer

nCodigoPDVOnline = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("codigo_pdv_online").Value), 0, Form1.lojaAtual.Recordset.Fields("codigo_pdv_online").Value)

If nCodigoPDVOnline > 0 Then
   Dim rstTmp As New ADODB.Recordset
   'Dim cnConexaoUniversal
   Set rstTmp = cnTmp.Execute("SELECT * From off_tabelasincronismo Where (SincEnv = 1) And nometabela ='" & cTabela & "'")
   
   If rstTmp.RecordCount > 0 Then
       cRetorno = CStr(nCodigoPDVOnline) & "0"
   End If
   
End If


RetornaCodigoPDV_Online = cRetorno

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function GerarNovoCodigoTabela(cStringCNX As String, cNomeTabela As String, Optional bTirarCodigoLoja As Boolean) As Double
On Error GoTo asdahsdjsah

Dim cnCommand As New ADODB.Command

If cnTmp.State = adStateClosed Then
   cnTmp.Open cStringCNX
   cnTmp.CursorLocation = adUseClient
End If

With cnCommand
    Set .ActiveConnection = cnTmp
    .Parameters.Append .CreateParameter("@cNomeTabela", adVarChar, adParamInput, 100, cNomeTabela)
    .Parameters.Append .CreateParameter("@nValor", adBigInt, adParamOutput, 0)
    .CommandText = "NovoCodigoTabela"
    .CommandType = adCmdStoredProc
    .Execute
End With

If UCase(cNomeTabela) = "DADOSORC" Then
   Debug.Print "SEQUENCIA : " & vCodigoLoja & RetornaCodigoPDV_Online(cNomeTabela) & cnCommand.Parameters("@nValor").Value
End If

GerarNovoCodigoTabela = IIf(Not bTirarCodigoLoja, vCodigoLoja & IIf(Len(Trim(CStr(vCodigoLoja))) = 1, "0", ""), "") & RetornaCodigoPDV_Online(cNomeTabela) & cnCommand.Parameters("@nValor").Value

Exit Function
asdahsdjsah:
MsgBox Err.Description

End Function

Function RetornarCodigoLojaMatriz(nCodigoLoja As Integer, cnConsulta As ADODB.Connection) As Integer
On Error GoTo kdjskjdk

Dim nCodigoLojaMatriz As Integer
nCodigoLojaMatriz = cnConsulta.Execute("select isnull(codigolojamatriz,0) CodigoLoja from lojas where codigo=" & nCodigoLoja).Fields("CodigoLoja").Value
If nCodigoLojaMatriz = 0 Then
   nCodigoLojaMatriz = nCodigoLoja
End If

RetornarCodigoLojaMatriz = nCodigoLojaMatriz

Exit Function
kdjskjdk:
MsgBox Err.Description
End Function
Function VerSeALojaEFilial(nCodigoLoja As Integer, Optional cStringConection As String, Optional dDaoCnx As DAO_DinnamuS.conexao) As Boolean
On Error GoTo jsdkajskd
Dim rstTmp As New ADODB.Recordset

Set rstTmp = RetornarConexaoValida(cStringConection, dDaoCnx).Execute("select isnull(codigolojamatriz,0) CodigoLojaMatriz from lojas where codigo=" & nCodigoLoja)
With rstTmp
     If .Fields("CodigoLojaMatriz").Value > 0 Then
        VerSeALojaEFilial = True
     End If
End With



Exit Function
jsdkajskd:
MsgBox Err.Description

End Function
Function RetornarCodigoLojasDaRede(nCodigoLoja As Integer, Optional cStringConection As String, Optional dDaoCnx As DAO_DinnamuS.conexao) As String
On Error GoTo sdkjsk
Dim rstTmp As New ADODB.Recordset
Dim cnConexao As ADODB.Connection
Set cnConexao = RetornarConexaoValida(cStringConection, dDaoCnx)

Set rstTmp = cnConexao.Execute("select CODIGO from lojas where codigolojamatriz in ( " & _
"select l1.codigolojamatriz from lojas l1 where l1.codigo= " & nCodigoLoja & _
") or codigo in " & _
"( " & _
"select l1.codigolojamatriz from lojas l1 where l1.codigo=" & nCodigoLoja & _
")" & _
"union " & _
"select l3.codigo from lojas l3 where l3.codigo=" & nCodigoLoja & " or l3.codigolojamatriz=" & nCodigoLoja)

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              cStringRetorno = cStringRetorno & .Fields("codigo").Value
              .MoveNext
              If Not .EOF Then cStringRetorno = cStringRetorno & ","
        Wend
     End If
End With

RetornarCodigoLojasDaRede = cStringRetorno

Exit Function
sdkjsk:
MsgBox Err.Description
End Function

Function RetornarConexaoValida(Optional cStringConection As String, Optional dDaoCnx As DAO_DinnamuS.conexao) As ADODB.Connection
On Error GoTo kdjskdjsk
Dim cnConexao As ADODB.Connection
If Len(Trim(cStringConection)) > 0 Then
   Set cnConexao = New ADODB.Connection
   cnConexao.CursorLocation = adUseClient
   cnConexao.ConnectionString = cStringConection
   cnConexao.Open
Else
   Set cnConexao = dDaoCnx.GetObjetoConexao
End If

Set RetornarConexaoValida = cnConexao

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Public Function Exclusao_do_Arquivo(cNomeArquivo As String) As Boolean
On Error GoTo kdjskdjsk

Kill cNomeArquivo

Exclusao_do_Arquivo = True



Exit Function
kdjskdjsk:
MsgBox Err.Description

End Function

Public Function PegarDadosSuperUsuario() As Collection
On Error GoTo ksjdkasj
Dim clDadosUsuario As New Collection
Dim cConteudoArquivo As String
Dim vrDados As Variant

If Len(Trim(Dir("userpwdsa.txt"))) > 0 Then
    cConteudoArquivo = LerArquivo("userpwdsa.txt")
    
    If Len(Trim(cConteudoArquivo)) > 0 Then
       vrDados = Split(cConteudoArquivo, ";")
    End If
    
    clDadosUsuario.Add Replace(Replace(vrDados(0), vbCr, ""), vbLf, ""), "UserID"
    
    clDadosUsuario.Add Replace(Replace(vrDados(1), vbCr, ""), vbLf, ""), "Password"
    
    Set PegarDadosSuperUsuario = clDadosUsuario
End If

Exit Function
ksjdkasj:
MsgBox Err.Description
End Function


Public Function VerificarDataUltimoAcesso() As Date
On Error GoTo FalhaInici
  VerificarDataUltimoAcesso = CDate("01/01/01")
 
Exit Function
FalhaInici:
MsgBox Err.Description

 
End Function



Function RetornaCodigoFilialPadrao(nCodigoLoja As Integer) As Integer
On Error GoTo skdjskjd
Dim nCodigo As Integer
Dim bAbrirCnx As Boolean
If cnConexaoUniversal.State <> 1 Then
   AbrirConexaoUniversal True
   bAbrirCnx = True
End If

nCodigo = cnConexaoUniversal.Execute("select codigofilial from filial where codigoloja=" & nCodigoLoja).Fields("codigofilial").Value

RetornaCodigoFilialPadrao = nCodigo

If bAbrirCnx Then
   FechaConexaoUniversal , True
End If

Exit Function
skdjskjd:
MsgBox Err.Description
End Function


Function RetornaCodigoLojaMatriz() As Integer
On Error GoTo skdjskjd
Dim nCodigo As Integer
nCodigo = IIf(IsNull(Form1.lojaAtual.Recordset!codigolojamatriz), 0, Form1.lojaAtual.Recordset!codigolojamatriz)
If nCodigo = 0 Then
   RetornaCodigoLojaMatriz = Form1.lojaAtual.Recordset!Codigo
Else
  RetornaCodigoLojaMatriz = Form1.lojaAtual.Recordset!codigolojamatriz
End If
Exit Function
skdjskjd:
MsgBox Err.Description
End Function



Function testeform()
            frmLimparBaseFilial.Show 0
            
            frmLimparBaseFilial.LimparBaseDaFilial
End Function
Public Function ConsultarMunicipio(nCodigoMunicipio As Long) As Collection
On Error GoTo skdjskjd
Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset
Set rstTmp = RetornarOBJ_DAO().GerarResultSet("SELECT TOP 1  CEP.UF, CEP.LOGRADOURO, CEP.BAIRRO,CEP.CODMUNICIPIO ,CEP_MUNICIPIO.MUNICIPIO " & _
"FROM         CEP INNER JOIN " & _
                      "CEP_MUNICIPIO ON CEP.CODMUNICIPIO = CEP_MUNICIPIO.CODIGO WHERE CEP.CODMUNICIPIO=" & nCodigoMunicipio)
                      
With rstTmp
    If .AbsolutePosition > 0 Then
        clRetorno.Add Trim(.Fields("LOGRADOURO").Value), "LOGRADOURO"
        clRetorno.Add Trim(.Fields("BAIRRO").Value), "BAIRRO"
        clRetorno.Add Trim(.Fields("MUNICIPIO").Value), "MUNICIPIO"
        clRetorno.Add .Fields("CODMUNICIPIO").Value, "CODMUNICIPIO"
        clRetorno.Add .Fields("UF").Value, "UF"
    End If
End With
   
Set ConsultarMunicipio = clRetorno

Exit Function
skdjskjd:
MsgBox Err.Description

End Function

Public Function CEP_Consultar(cCEP As String) As Collection
On Error GoTo skdjskjd
Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset
Set rstTmp = RetornarOBJ_DAO().GerarResultSet("SELECT  CEP.UF, CEP.LOGRADOURO, CEP.BAIRRO,CEP.CODMUNICIPIO ,CEP_MUNICIPIO.MUNICIPIO " & _
"FROM         CEP INNER JOIN " & _
                      "CEP_MUNICIPIO ON CEP.CODMUNICIPIO = CEP_MUNICIPIO.CODIGO WHERE CEP.CEP='" & cCEP & "'")
                      
With rstTmp
    If .AbsolutePosition > 0 Then
        clRetorno.Add Trim(.Fields("LOGRADOURO").Value), "LOGRADOURO"
        clRetorno.Add Trim(.Fields("BAIRRO").Value), "BAIRRO"
        clRetorno.Add Trim(.Fields("MUNICIPIO").Value), "MUNICIPIO"
        clRetorno.Add .Fields("CODMUNICIPIO").Value, "CODMUNICIPIO"
        clRetorno.Add .Fields("UF").Value, "UF"
    End If
End With
   
Set CEP_Consultar = clRetorno

Exit Function
skdjskjd:
MsgBox Err.Description

End Function
Public Function CEP_Consultar_Municipios(cUF As String) As ADODB.Recordset
On Error GoTo skdjskjd
Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset
Set rstTmp = RetornarOBJ_DAO().GerarResultSet("select distinct cm.codigo,ltrim(rtrim( cm.municipio)) municipio " & _
    "from cep c " & _
        "inner join cep_municipio cm " & _
            "on c.codmunicipio=cm.codigo " & _
    "where c.uf='" & cUF & "' " & _
    "order by ltrim(rtrim( cm.municipio))")
                      
   
Set CEP_Consultar_Municipios = rstTmp

Exit Function
skdjskjd:
MsgBox Err.Description
End Function
Public Function CEP_Consultar_Bairro(nCodigoMunicipio As Long) As ADODB.Recordset
On Error GoTo skdjskjd
Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset
Set rstTmp = RetornarOBJ_DAO().GerarResultSet("select distinct ltrim(rtrim(c.bairro)) bairro " & _
    "from cep c " & _
        "inner join cep_municipio cm " & _
            "on c.codmunicipio=cm.codigo " & _
    "where c.codmunicipio=" & nCodigoMunicipio & _
    " order by ltrim(rtrim(c.bairro))")
                      
   
Set CEP_Consultar_Bairro = rstTmp

Exit Function
skdjskjd:
MsgBox Err.Description
End Function



Public Function RetornarOBJ_DAO() As DAO_DinnamuS.conexao
On Error GoTo skdjskjd

If dDao Is Nothing Then
   Set dDao = New DAO_DinnamuS.conexao
End If
If dDao.GetObjetoConexao.State <> ADODB.adStateOpen Then
   dDao.AbrirConexaoUniversal True
End If

Set RetornarOBJ_DAO = dDao

Exit Function
skdjskjd:
MsgBox Err.Description

End Function

Public Function DeixarSomenteAlfaNum(cTexto As String) As String
On Error GoTo skdjskjd

Dim cRetorno As String

For i = 1 To Len(cTexto)
    If UCase(Mid(cTexto, i, 1)) Like "[A-Z]" Or UCase(Mid(cTexto, i, 1)) Like "[0-9]" Then
        cRetorno = cRetorno & Mid(cTexto, i, 1)
    End If
Next

DeixarSomenteAlfaNum = cRetorno

Exit Function
skdjskjd:
MsgBox Err.Description

End Function


Public Function DeixarSomenteNumero(cTexto As String) As String
On Error GoTo skdjskjd

Dim cRetorno As String

For i = 1 To Len(cTexto)
    If Mid(cTexto, i, 1) Like "[1234567890]" Then
        cRetorno = cRetorno & Mid(cTexto, i, 1)
    End If
Next

DeixarSomenteNumero = cRetorno

Exit Function
skdjskjd:
MsgBox Err.Description

End Function

Function CarregarDataCombo(cbCombo As DataCombo, rstDados As ADODB.Recordset, cListField As String, cBoundColumn As String, cValorPadrao As String, bCarregarValorPadrao As Boolean) As DataCombo
On Error GoTo kdfjdkjk

Set cbCombo.RowSource = rstDados

cbCombo.ListField = cListField

cbCombo.BoundColumn = cBoundColumn

If bCarregarValorPadrao Then
   cbCombo.BoundText = cValorPadrao
End If

Set CarregarDataCombo = cbCombo

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function

Function TratarNulo(cValor, cValorPadrao As String) As String
On Error GoTo kdfjdkjk

If IsNull(cValor) Then
   TratarNulo = cValorPadrao
Else
   TratarNulo = cValor
End If

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function

Function TirarVirgulaColocaPonto_Numero(cNumero) As String
On Error GoTo kdfjdkjk

TirarVirgulaColocaPonto_Numero = Replace(IIf(IsNull(cNumero), "0", cNumero), ",", ".")
Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function
Function RetornarSomenteNumeros(cNumero As String) As String
On Error GoTo kdfjdkjk
Dim cRetorno As String

For i = 1 To Len(cNumero)
    If Mid(cNumero, i, 1) Like "[0-9]" Then
       cRetorno = cRetorno & Mid(cNumero, i, 1)
    End If
Next

RetornarSomenteNumeros = cRetorno

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function


Public Function PegarDadosVencimentoCliente(dCNX As DAO_DinnamuS.conexao, nCodigoCliente As Long) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dCNX.GerarResultSet("select vencimento,isnull(opcaodevencimento,'Mês Seguinte') opcaodevencimento from clientes where codigo=" & nCodigoCliente)
With rstTmp
    If .AbsolutePosition > 0 Then
         If Not IsNull(.Fields("vencimento").Value) Then
            clRetorno.Add .Fields("vencimento").Value
            clRetorno.Add .Fields("opcaodevencimento").Value
         End If
    End If
End With

Set PegarDadosVencimentoCliente = clRetorno
Exit Function
skdjskj:
MsgBox Err.Description
 
End Function


Public Function FormatarNumeroQuery(nNumero As Currency) As String
On Error GoTo skdjskj

FormatarNumeroQuery = Replace(CStr(nNumero), ",", ".")

Exit Function
skdjskj:
MsgBox Err.Description


End Function
Function FormatarNumeroPadraoRegional_2(cTextoDados As String) As String
On Error GoTo skdjskk
Dim cNumeroCorrido As String
Dim nPosDigitoSeparador As Integer

nPosDigitoSeparador = IIf(InStr(cTextoDados, ".") > 0, InStr(cTextoDados, "."), InStr(cTextoDados, ","))
If nPosDigitoSeparador > 0 Then
    If Len(cTextoDados) - nPosDigitoSeparador > 2 Then
        cTextoDados = Mid(cTextoDados, 1, nPosDigitoSeparador + 2)
    End If
End If

cNumeroCorrido = Replace(Replace(FormatarNumero2(cTextoDados), Get_DigitoDinheiro, ""), Get_AgrupamentoDinheiro, "")

FormatarNumeroPadraoRegional_2 = Mid(cNumeroCorrido, 1, Len(cNumeroCorrido) - 2) & Get_DigitoDinheiro & Right(cNumeroCorrido, 2)

Exit Function
skdjskk:
MsgBox Err.Description
End Function


Function FormatarNumeroPadraoRegional(cTextoDados As String) As String
On Error GoTo skdjskk
Dim cNumeroCorrido As String

cNumeroCorrido = Replace(Replace(FormatarNumero2(cTextoDados), Get_DigitoDinheiro, ""), Get_AgrupamentoDinheiro, "")

FormatarNumeroPadraoRegional = Mid(cNumeroCorrido, 1, Len(cNumeroCorrido) - 2) & Get_DigitoDinheiro & Right(cNumeroCorrido, 2)

Exit Function
skdjskk:
MsgBox Err.Description
End Function


Function UsuarioPermissaoDeAcesso(dDaoIdUsuario As DAO_DinnamuS.conexao, nIdusuario As Integer, cNomeModulo As String, nLoja As Integer) As Integer
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoIdUsuario.GerarResultSet("select * from acessousuario where codusuario=" & nIdusuario & " and nomeopcao='" & Trim(cNomeModulo) & "' and acesso='S' and nivel like '" & nLoja & "%'")
If rstTmp.RecordCount > 0 Then
    UsuarioPermissaoDeAcesso = nIdusuario
End If

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function MultiFilial_VerSeLojaEFilial(dDaoCnx As DAO_DinnamuS.conexao) As Integer
On Error GoTo aksjdaksjdak
Dim nCodigoFilial As Integer
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoCnx.GerarResultSet("select isnull(DadosDaFilial,'') DadosDaFilial from Sincronismo_DadosFilial")
With rstTmp
     If .RecordCount > 0 Then
        Dim cDados As String
        cDados = .Fields("DadosDaFilial").Value
        If Len(Trim(cDados)) > 0 Then
            Dim clDados As New Collection
            Set clDados = TratarCodigoFilial(cDados)
            nCodigoFilial = clDados("CodigoLoja")
        Else
            nCodigoFilial = 0
        End If
        
     End If
End With


MultiFilial_VerSeLojaEFilial = nCodigoFilial

Exit Function
aksjdaksjdak:
MsgBox Err.Description

End Function



Function TratarCodigoFilial(cStringCodificada As String) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim vrDadosFilial  As Variant
Dim vrDadosCampo  As Variant
Dim cString As String
cString = Replace(Replace(cStringCodificada, vbCr, ""), vbLf, "")
vrDadosFilial = Split(Base64Decode(cString), ";")

vrDadosCampo = Split(vrDadosFilial(0), ":")

nCodigoLoja = CInt(vrDadosCampo(1))
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoLoja"

vrDadosCampo = Split(vrDadosFilial(1), ":")
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoFilial"

Set TratarCodigoFilial = clRetorno

Exit Function
skdjskj:
MsgBox Err.Description

End Function



Function Colecao_LocalizarItem(clColecao As Collection, cValor As String) As Boolean
On Error GoTo skdjskj

For i = 1 To clColecao.Count

    If clColecao(i) = cValor Then
       Colecao_LocalizarItem = True
       Exit For
    End If
Next


Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Colecao_LocalizarItemCodigo(clColecao As Collection, cValor As String) As Integer
On Error GoTo skdjskj

For i = 1 To clColecao.Count

    If clColecao(i) = cValor Then
       Colecao_LocalizarItemCodigo = i
       Exit For
    End If
Next


Exit Function
skdjskj:
MsgBox Err.Description

End Function


Function VerificarPodeLiberarDesconto(nUsuario As Long, nValorDesconto As Currency, nValorNota As Currency, dDaoCnx As DAO_DinnamuS.conexao) As Boolean
On Error GoTo ksdjskdj

Dim nPercentualDescontoNota As Currency
Dim nPercentualDescontoDisponivel As Currency

nPercentualDescontoDisponivel = Venda_LimiteDeDescontoParaUsuario(nUsuario, dDaoCnx)

nPercentualDescontoNota = Round2(nValorDesconto / nValorNota, 2) * 100

If nPercentualDescontoNota > nPercentualDescontoDisponivel Then
   If VerificaAcesso("LiberarDesconto", , False) = 1 Then
      VerificarPodeLiberarDesconto = True
   End If
   
ElseIf nPercentualDescontoNota < nPercentualDescontoDisponivel Then
      If VerificaAcesso("Reduzirdesconto", , False) = 1 Then
         VerificarPodeLiberarDesconto = True
      End If
End If

Exit Function

ksdjskdj:
MsgBox Err.Description
End Function


Function Venda_LimiteDeDescontoParaUsuario(nCodUsuarioSolicitador As Long, dDaoCnx As DAO_DinnamuS.conexao) As Currency
Dim nPercMaximo As Currency
Dim rstTmp As New ADODB.Recordset
nPercMaximo = -1


Set rstTmp = dDaoCnx.GerarResultSet("select isnull(ativarlimitedesc,0) ativarlimitedesc, isnull(descontomaximo,0) descontomaximo from usuario where codigo=" & nCodUsuarioSolicitador)
With rstTmp
     If .AbsolutePosition > 0 Then
        If .Fields("ativarlimitedesc").Value Then
           nPercMaximo = .Fields("descontomaximo").Value
        Else
            nPercMaximo = IIf(IsNull(Form1.lojaAtual.Recordset!descontomaximo), 0, Form1.lojaAtual.Recordset!descontomaximo)
        End If
     End If
End With

Venda_LimiteDeDescontoParaUsuario = nPercMaximo

Exit Function
skjdskj:
MsgBox Err.Description

End Function

Function BuscarCampoNoRstSemMSGError(rstTmp As ADODB.Recordset, cCampo As String) As String
On Error GoTo sdjskdjk

For i = 0 To rstTmp.Fields.Count - 1
    If LCase(rstTmp(i).name) = LCase(cCampo) Then
       BuscarCampoNoRstSemMSGError = IIf(IsNull(rstTmp(cCampo).Value), "", rstTmp(cCampo).Value)
       Exit Function
    End If
Next


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

Function AtualizarCOOVenda(dDaoDinnamus As DAO_DinnamuS.conexao, nCodigoVenda As Double, cCOO As String) As Boolean
On Error GoTo djsdkjsk

AtualizarCOOVenda = dDaoDinnamus.ExecutaSQL("UPDATE DADOSORC SET COO='" & cCOO & "' WHERE CODIGO=" & nCodigoVenda)




Exit Function
djsdkjsk:
MsgBox Err.Description
End Function

Function BlobToFile(fld As ADODB.Field, Filename As String, Optional ChunkSize As Long = 8192) As Boolean
On Error GoTo skdjskj
    Dim FNum As Integer, BytesLeft As Long, bytes As Long
    Dim Tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    'If (fld.attributes And adFldLong) = 0 Then
    '    Err.Raise 1001, , "Field doesn't support the GetChunk method."
    'End If
    ' Open the file;, delete it firstoverwrite it if necessary.' Delete the
    ' file if it exists already, then create a new one.
    
    If Dir$(Filename) <> "" Then Kill Filename
    
    FNum = FreeFile
    Open Filename For Binary As FNum
    ' Read the field's contents, and write it the data to the file.
    BytesLeft = fld.ActualSize
    
    Do While BytesLeft
        bytes = BytesLeft
        If bytes > ChunkSize Then bytes = ChunkSize
        Tmp = fld.GetChunk(bytes)
        Put #FNum, , Tmp
        BytesLeft = BytesLeft - bytes
    Loop
    
    Close #FNum
    
    BlobToFile = True
Exit Function
skdjskj:
MsgBox Err.Description
 Close #FNum
End Function

Function Round2(valor, casa)
On Error GoTo skjskjdk

Round2 = Int(valor * 10 ^ casa + 1 / 2) / 10 ^ casa



Exit Function
skjskjdk:
MsgBox Err.Description

End Function
