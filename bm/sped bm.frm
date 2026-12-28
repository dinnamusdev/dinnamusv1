VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Tratar Arquivo"
   ClientHeight    =   2490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7275
   LinkTopic       =   "Form1"
   ScaleHeight     =   2490
   ScaleWidth      =   7275
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtIDMOV 
      Height          =   315
      Left            =   1425
      TabIndex        =   5
      Top             =   1110
      Width           =   570
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Processar Arquivo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   2310
      TabIndex        =   3
      Top             =   1560
      Width           =   2505
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   300
      Left            =   6390
      TabIndex        =   2
      Top             =   705
      Width           =   780
   End
   Begin VB.TextBox txtArquivo 
      Height          =   330
      Left            =   150
      TabIndex        =   1
      Text            =   "E:\DinnamuS\SPED\bm\JAN2012\Ecf_Jan2012.txt"
      Top             =   705
      Width           =   6255
   End
   Begin VB.Label Label2 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "ID_Mov"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   4
      Top             =   1110
      Width           =   1290
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Arquivo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   0
      Top             =   360
      Width           =   1290
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private ID_ECF As String
Private dDao As New DAO_DinnamuS.Conexao
Private ID_MOV_SPED As Long
Private GT_INICIAL_PERIODO As Currency
Private GT_ATUAL_PERIODO As Currency
Private Sub Command1_Click()
Dim cArquivo As String
txtArquivo = BuscaArquivo(Me, "*.*", CurDir, "Localizar MF", "*.*")

End Sub

Public Function ProcessarSped(cArquivo As String, nIDMov As Long) As Boolean
On Error GoTo skdjskj
Dim cConteudoArquivo As String
Dim tsArquivoSPed As TextStream

Set tsArquivoSPed = AbrirArquivo_FSO2(cArquivo)

cConteudoArquivo = ProcessarSped_Acao(tsArquivoSPed, cArquivo)

tsArquivoSPed.Close

If Not cConteudoArquivo Like "*ERRO*" Then
   If dDao.IniciarTransaction Then
     If ProcessarSped_GravarNoMovimento(nIDMov, cConteudoArquivo, ID_ECF) Then
        ProcessarSped = True
        dDao.GravarTransacao
     Else
        dDao.DefazerTransacao
     End If
   End If
End If

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function ProcessarSped_Acao(tsArquivo As TextStream, cNomeArquivo As String) As String
On Error GoTo skdjskj
Dim cConteudoArquivo As String
Dim cRetorno As String
Dim cGTInicio As String

cGTInicio = InputBox("Digite o GT Inicial do Periodo", "GT Inicial")

If Not IsNumeric(cGTInicio) Then
    Exit Function
End If

GT_INICIAL_PERIODO = CCur(cGTInicio)
'GT_ATUAL_PERIODO = CCur(cGTInicio)

'BLOCO C400
cRetorno = ProcessarSped_RegistroC400(tsArquivo)
If cRetorno = "ERRO" Then Exit Function
cConteudoArquivo = cConteudoArquivo & cRetorno & vbCrLf

'bloco C405
Set tsArquivo = AbrirArquivo_FSO2(cNomeArquivo)

cRetorno = ProcessarSped_RegistroC405(tsArquivo)
If cConteudoArquivo = "ERRO" Then Exit Function
cConteudoArquivo = cConteudoArquivo & cRetorno & vbCrLf




ProcessarSped_Acao = cConteudoArquivo

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Public Function ProcessarSPed_PegarNomeProduto(cCod As String) As ADODB.Recordset
On Error GoTo fkdjfkdj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select * from bm_prod where codigo='" & cCod & "'")

Set ProcessarSPed_PegarNomeProduto = rstTmp

Exit Function
fkdjfkdj:
MsgBox Err.Description

End Function
Public Function ProcessarSped_GravarNoMovimento(nIDMovimento As Long, cDados As String, cSerialECF As String) As Boolean
On Error GoTo fkdjfkdj

Dim cRegistro As String
Dim vrDadosRegistro As Variant
Dim vrDados As Variant
Dim nID_mov_det As String
Dim cRegistro0200 As String
Dim cRegistro0190 As String
vrDados = Split(Replace(cDados, vbLf, ""), vbCr)

dDao.ExecutaSQL "delete from sped_mov_det where id_mov =" & nIDMovimento & " and serial_ecf='" & cSerialECF & "'"

For i = 0 To UBound(vrDados)
    DoEvents
    Me.Caption = "Processando : " & Arredonda(i / UBound(vrDados), 2) * 100 & " %"
    cRegistro = Mid(vrDados(i), 2, 4)
    If Len(Trim(vrDados(i))) > 0 Then
        nID_mov_det = dDao.GerarNovoCodigoTabela(dDao.GetObjetoConexao.ConnectionString, "sped_mov_det")
        If Not dDao.ExecutaSQL("insert into sped_mov_det(id_mov_det,id_mov,codigo_registro,conteudo,serial_ecf) values" & _
        "(" & nID_mov_det & "," & nIDMovimento & ",'" & cRegistro & "','" & vrDados(i) & "','" & cSerialECF & "')") Then Exit Function
        
        
    If cRegistro = "C470" Then
            vrDadosRegistro = Split(vrDados(i), "|")
            Dim rstDadosProduto As New ADODB.Recordset
            Set rstDadosProduto = ProcessarSPed_PegarNomeProduto(CStr(vrDadosRegistro(2)))
            
            
            cRegistro0200 = "|0200|" & vrDadosRegistro(2) & "|" & rstDadosProduto.Fields("nome").value & "|||UN|00|" & IIf(Trim(rstDadosProduto.Fields("ncm").value) = "", "64052000", rstDadosProduto.Fields("ncm").value) & "||||" & IIf(rstDadosProduto.Fields("st").value = "P", "17,00", "0") & "|"
            
            If dDao.GerarResultSet("select 1 from sped_mov_det where id_mov=" & nIDMovimento & " and codigo_registro='0200' and conteudo like '|0200|" & vrDadosRegistro(2) & "|%'").RecordCount = 0 Then
               
               nID_mov_det = dDao.GerarNovoCodigoTabela(dDao.GetObjetoConexao.ConnectionString, "sped_mov_det")
               
               'PROCURAR SE JA EXISTE O PRODUTO NO REGISTRO 0200
               If Not dDao.ExecutaSQL("insert into sped_mov_det(id_mov_det,id_mov,codigo_registro,conteudo,serial_ecf) values" & _
               "(" & nID_mov_det & "," & nIDMovimento & ",'0200','" & cRegistro0200 & "','" & cSerialECF & "')") Then Exit Function
               
                 'PROCURAR SE JA EXISTE A UNIDADE
                 If dDao.GerarResultSet("select 1 from sped_mov_det where id_mov=" & nIDMovimento & " and codigo_registro='0190' and conteudo like '|0190|UN|%'").RecordCount = 0 Then
                    nID_mov_det = dDao.GerarNovoCodigoTabela(dDao.GetObjetoConexao.ConnectionString, "sped_mov_det")
                    
                    cRegistro0190 = "|0190|UN|UNIDADE|"
                    If Not dDao.ExecutaSQL("insert into sped_mov_det(id_mov_det,id_mov,codigo_registro,conteudo,serial_ecf) values" & _
                   "(" & nID_mov_det & "," & nIDMovimento & ",'0190','" & cRegistro0190 & "','" & cSerialECF & "')") Then Exit Function
          
                 
                 End If
        
        
            End If
        End If
    End If
Next


ProcessarSped_GravarNoMovimento = True

Exit Function
fkdjfkdj:
MsgBox Err.Description
End Function
Public Function ProcessarSped_RegistroC405(cArquivo As TextStream) As String
On Error GoTo skdjskj
Dim cRetorno As String
Dim cLinha As String
Dim cContadorReinicio As String
Dim cContadorCRZ As String
Dim bInicioReducoesDiarias As Boolean
Dim nContadorDeLinhas As Integer
Dim vrDados As Variant
Dim DT_DOC As String
Dim CRZ As String
Dim cNUM_COO_FIN As String
Dim GT_FIM As String
Dim VL_BRT As String
Dim cCOOFinal As String
Dim CRO As String
Dim C420 As String
Dim C460 As String
Dim clDadosInvertido As New Collection
Dim clDados As New Collection
Dim C490 As String
cRetorno = ""

bInicioReducoesDiarias = False

''cArquivo.Close

While Not cArquivo.AtEndOfStream
    Debug.Print cLinha
    cLinha = cArquivo.ReadLine
    
    If cLinha Like "*REDU*ES DI*RIAS*" Then
       bInicioReducoesDiarias = True
    End If
    
    If bInicioReducoesDiarias Then
       If cLinha Like "*" & cContadorReinicio & "* " & "*/*/*" Then
          clDadosInvertido.Add cLinha
          cLinha = cArquivo.ReadLine
          clDadosInvertido.Add cLinha
       End If
    End If
Wend

For i = clDadosInvertido.Count To 1 Step -2
    clDados.Add clDadosInvertido(i - 1)
    clDados.Add clDadosInvertido(i)

Next


For i = 1 To clDados.Count
        cLinha = clDados(i)
        
        'If cLinha Like "*Contador de Reinício*" Then
        '   cContadorReinicio = Right(cLinha, 4)
        'End If
        
        
        'If bInicioReducoesDiarias Then
            
           'If cLinha Like "*" & cContadorReinicio & "* " & "*/*/*" Then
            
              vrDados = Split(cLinha, " ")
            
              If Not IsNumeric(cCOOFinal) Then
                cCOOFinal = InputBox("Digite o COO da Redução do dia [" & Format(vrDados(2), "dd/mm/yyyy") & "]", "COO da Redução Z")
              Else
                cCOOFinal = CDbl(cCOOFinal) + 1
              End If
              If Len(Trim(cCOOFinal)) = 0 Then Exit Function
              
              For j = 4 To UBound(vrDados)
                 If IsNumeric(vrDados(j)) Then
                    VL_BRT = vrDados(j)
                 End If
              Next
              
              CRO = Right(vrDados(1), 3)
              
              CRZ = vrDados(0)
              
              DT_DOC = Format(vrDados(2), "ddmmyyyy")
              DoEvents
              Me.Caption = "Processando data : " & DT_DOC
              
              i = i + 1
              
              cLinha = clDados(i)
              
              C420 = ProcessarSped_RegistroC420(cLinha)
              
              C460 = ProcessarSped_RegistroC460(cLinha, cCOOFinal, DT_DOC)
              
              C490 = ProcessarSped_RegistroC490(cLinha)
               
              If GT_ATUAL_PERIODO = 0 Then
                GT_ATUAL_PERIODO = GT_INICIAL_PERIODO
              Else
                GT_ATUAL_PERIODO = GT_ATUAL_PERIODO + CCur(VL_BRT)
              End If
               
              cRetorno = cRetorno & "|C405|" & DT_DOC & "|" & CRO & "|" & CRZ & "|" & Format(cCOOFinal, "000000") & "|" & Format(GT_ATUAL_PERIODO, "0.00") & "|" & Format(VL_BRT, "0.00") & "|" & vbCrLf & C420 & C460 & C490
              
              
              
           'End If
          
        'End If
        
        'If cLinha Like "*REDU*ES DI*RIAS*" Then
        '    bInicioReducoesDiarias = True
        'End If
        
Next

ProcessarSped_RegistroC405 = cRetorno

Exit Function
skdjskj:
MsgBox Err.Description
ProcessarSped_RegistroC405 = "ERRO"
Resume Next
End Function
Public Function ProcessarSped_RegistroC420(cDados As String) As String
On Error GoTo skdjskj
Dim cRetorno As String
Dim vrDados As Variant
Dim cTotalizadores As String
Dim cTotalizadorParcial As Variant
vrDados = Split(cDados, " ")

For i = 0 To UBound(vrDados)
    cTotalizadores = vrDados(i)
    If cTotalizadores Like "*T*%*" Then 'TRIBUTAÇÃO NORMAL
        cTotalizadorParcial = Split(cTotalizadores, "=")
        cRetorno = cRetorno & "|C420|01" & Replace(Replace(cTotalizadorParcial(0), ",", ""), "%", "") & "|" & cTotalizadorParcial(1) & "|01||" & vbCrLf
    ElseIf cTotalizadores Like "*F=*" Then 'substituicao tributaria
         cTotalizadorParcial = Split(cTotalizadores, "=")
         cRetorno = cRetorno & "|C420|F2" & "|" & cTotalizadorParcial(1) & "|||" & vbCrLf
    ElseIf cTotalizadores Like "*d=*" Then 'desconto tributado
         cTotalizadorParcial = Split(cTotalizadores, "=")
         cRetorno = cRetorno & "|C420|DT" & "|" & cTotalizadorParcial(1) & "|||" & vbCrLf
    ElseIf cTotalizadores Like "*c=*" Then 'cancelamento
         cTotalizadorParcial = Split(cTotalizadores, "=")
         cRetorno = cRetorno & "|C420|CAN-T" & "|" & cTotalizadorParcial(1) & "|||" & vbCrLf
    End If

Next


ProcessarSped_RegistroC420 = cRetorno

Exit Function
skdjskj:
MsgBox Err.Description
ProcessarSped_RegistroC420 = "ERRO"

End Function
Public Function ProcessarSped_RegistroC460_DistribuirItens(nValor As Currency, St As String, ByRef nCOO_Reducao As String, cDataReducao As String, cTotalizador As String) As String
On Error GoTo skdjsjk
Dim cRegistros_C460_C470 As String
Dim cRetorno As String
Dim cnComando As New ADODB.Command
cnComando.ActiveConnection = dDao.GetObjetoConexao
cnComando.CommandText = "DistribuirValores"
cnComando.CommandType = adCmdStoredProc
cnComando.Parameters.Append cnComando.CreateParameter("valorvenda", adCurrency, adParamInput, , nValor)
cnComando.Parameters.Append cnComando.CreateParameter("st", adVarChar, adParamInput, 1, St)
cnComando.Parameters.Append cnComando.CreateParameter("retorno", adVarChar, adParamOutput, 8000, "")
cnComando.Execute

cRetorno = cnComando.Parameters("retorno").value
Dim cValor As String
Dim vrDados As Variant
Dim vrDadosProduto As Variant
Dim vrDadosProdutoFracao As Variant
vrDados = Split(cRetorno, vbCr)
Dim cValorDocumento As String
For i = 0 To UBound(vrDados) - 1
    'Debug.Print vrDados(i)
    If vrDados(i) Like "*Valor :*" Then
       cValor = Replace(Trim(Replace(vrDados(i), "Valor :", "")), ".", ",")
       cRegistros_C460_C470 = cRegistros_C460_C470 & "|C460|2D|00|" & Format(nCOO_Reducao, "000000") & "|" & cDataReducao & "|" & Format(cValor, "0.00") & "|0|0|||" & vbCrLf
       nCOO_Reducao = nCOO_Reducao + 1
    Else
        vrDadosProduto = Split(vrDados(i), " ")
        
        If vrDadosProduto(0) Like "*Produto*" Then
           cValorDocumento = vrDadosProduto(3)
           If i + 1 <= UBound(vrDados) - 1 Then
              vrDadosProdutoFracao = Split(vrDados(i + 1), " ")
              If vrDadosProdutoFracao(0) Like "*Fracao*" Then
                 cValorDocumento = CCur(Replace(cValorDocumento, ".", ",")) + CCur(Replace(vrDadosProdutoFracao(1), ".", ","))
                i = i + 1
              End If
           End If
           cRegistros_C460_C470 = cRegistros_C460_C470 & "|C470|" & vrDadosProduto(1) & "|1|0|UN|" & Replace(cValorDocumento, ".", ",") & "|" & IIf(St = "P", "000", "060") & "|5102|" & IIf(St = "P", cTotalizador, "0") & "|0|0|" & vbCrLf
        End If
    End If
Next

ProcessarSped_RegistroC460_DistribuirItens = cRegistros_C460_C470

Exit Function
skdjsjk:
MsgBox Err.Description
Resume Next
End Function
Public Function ProcessarSped_RegistroC460(cDados As String, nCOO_Reducao As String, cDataReducao As String) As String
On Error GoTo skdjskj
Dim cRetorno As String
Dim vrDados As Variant
Dim cTotalizadores As String
Dim cTotalizadorParcial As Variant
Dim C460 As String
Dim c470 As String
 

vrDados = Split(cDados, " ")

For i = 0 To UBound(vrDados)
    cTotalizadores = vrDados(i)
    If cTotalizadores Like "*T*%*" Then 'TRIBUTAÇÃO NORMAL
        cTotalizadorParcial = Split(cTotalizadores, "=")
        'nCOO_Reducao = nCOO_Reducao + 1
        
        'C460 = C460 & "|C460|2D|00|" & Format(nCOO_Reducao, "000000") & "|" & cDataReducao & "|" & cTotalizadorParcial(1) & "|0|0|||" & vbCrLf
        'c470 = "|C470|001|1|0|UN|" & cTotalizadorParcial(1) & "|000|5102|" & Replace(Replace(cTotalizadorParcial(0), "%", ""), "T", "") & "|0|0|" & vbCrLf

        C460 = C460 & ProcessarSped_RegistroC460_DistribuirItens(CCur(cTotalizadorParcial(1)), "P", nCOO_Reducao, cDataReducao, Replace(Replace(cTotalizadorParcial(0), "%", ""), "T", ""))

        'C460 = C460 & c470
        
    ElseIf cTotalizadores Like "*F=*" Then 'substituicao tributaria
         cTotalizadorParcial = Split(cTotalizadores, "=")
         
        'nCOO_Reducao = nCOO_Reducao - 1
        'C460 = C460 & "|C460|2D|00|" & Format(nCOO_Reducao, "000000") & "|" & cDataReducao & "|" & cTotalizadorParcial(1) & "|0|0|||" & vbCrLf
        'c470 = "|C470|001|1|0|UN|" & cTotalizadorParcial(1) & "|060|5102|0|0|0|" & vbCrLf
        C460 = C460 & ProcessarSped_RegistroC460_DistribuirItens(CCur(cTotalizadorParcial(1)), "S", nCOO_Reducao, cDataReducao, "")
        'C460 = C460 & c470
        
    ElseIf cTotalizadores Like "*d=*" Then 'desconto tributado
         cTotalizadorParcial = Split(cTotalizadores, "=")
        
    ElseIf cTotalizadores Like "*c=*" Then 'cancelamento
         cTotalizadorParcial = Split(cTotalizadores, "=")
         nCOO_Reducao = nCOO_Reducao + 1
         C460 = C460 & "|C460|2D|02|" & Format(nCOO_Reducao, "000000") & "|||||||" & vbCrLf
        
    End If

Next


ProcessarSped_RegistroC460 = C460

Exit Function
skdjskj:
MsgBox Err.Description
ProcessarSped_RegistroC460 = "ERRO"

End Function
Public Function ProcessarSped_RegistroC490(cDados As String) As String
On Error GoTo skdjskj
Dim cRetorno As String
Dim vrDados As Variant
Dim cTotalizadores As String
Dim cTotalizadorParcial As Variant
Dim C490 As String
Dim nPercICMS As Currency
Dim nBaseCalculoICMS As Currency
Dim VL_OPR As Currency
Dim nICMS As Currency
Dim CST As String

vrDados = Split(cDados, " ")

For i = 0 To UBound(vrDados)
    cTotalizadores = vrDados(i)
    If cTotalizadores Like "*T*%*" Or cTotalizadores Like "*F=*" Then   'TRIBUTAÇÃO NORMAL
        
        cTotalizadorParcial = Split(cTotalizadores, "=")
        
        
        If cTotalizadores Like "*T*%*" Then
           CST = "000"
           nPercICMS = CCur(Replace(Replace(cTotalizadorParcial(0), "T", ""), "%", ""))
           nBaseCalculoICMS = CCur(cTotalizadorParcial(1))
           nICMS = Arredonda(nBaseCalculoICMS * (nPercICMS / 100), 2)
           VL_OPR = nBaseCalculoICMS
        Else
           CST = "060"
           nBaseCalculoICMS = 0
           nPercICMS = 0
           nICMS = 0
           VL_OPR = CCur(cTotalizadorParcial(1))
           
        End If
        
        C490 = C490 & "|C490|" & CST & "|5102|" & nPercICMS & "|" & VL_OPR & "|" & nBaseCalculoICMS & "|" & nICMS & "||" & vbCrLf
        
    ElseIf cTotalizadores Like "*d=*" Then 'desconto tributado
         cTotalizadorParcial = Split(cTotalizadores, "=")
        
    ElseIf cTotalizadores Like "*c=*" Then 'cancelamento
         cTotalizadorParcial = Split(cTotalizadores, "=")
         
    End If

Next


ProcessarSped_RegistroC490 = C490

Exit Function
skdjskj:
MsgBox Err.Description
ProcessarSped_RegistroC490 = "ERRO"

End Function


Public Function ProcessarSped_RegistroC400(cArquivo As TextStream) As String
On Error GoTo skdjskj
Dim cRetorno As String
Dim cLinha As String
cRetorno = "|C400|2D"

While Not cArquivo.AtEndOfStream
        cLinha = cArquivo.ReadLine
        
        If cLinha Like "*BEMATECH*" Then
           cLinha = Replace(cLinha, "BEMATECH", "")
           
           cLinha = Mid(cLinha, 1, InStr(cLinha, "VER") - 1)
           
           cRetorno = cRetorno & "|" & Trim(cLinha)
        End If
        If cLinha Like "*FAB:*" Then
            ID_ECF = Replace(Mid(cLinha, InStr(cLinha, "FAB:")), "FAB:", "")
            cRetorno = cRetorno & "|" & Replace(Mid(cLinha, InStr(cLinha, "FAB:")), "FAB:", "")
        End If
        
        If cLinha Like "*ECF:*" Then
            cRetorno = cRetorno & "|" & Right(Replace(Mid(cLinha, InStr(cLinha, "ECF:"), 8), "ECF:", ""), 3) & "|"
        End If
        
Wend

ProcessarSped_RegistroC400 = cRetorno

Exit Function
skdjskj:
MsgBox Err.Description
ProcessarSped_RegistroC400 = "ERRO"
End Function


Private Sub Command2_Click()

If Trim(txtArquivo) <> "" And IsNumeric(txtIDMOV) Then
    If ArquivoExiste(txtArquivo) Then
        ID_MOV_SPED = txtIDMOV
        ID_ECF = ""
        GT_INICIAL_PERIODO = 0
        GT_ATUAL_PERIODO = 0
        If ProcessarSped(txtArquivo, ID_MOV_SPED) Then
            MsgBox "Registros sped importados com sucesso", vbInformation
        Else
            MsgBox "Falha na importação do sped", vbExclamation
        End If
    End If
End If

End Sub

Private Sub Form_Load()




IniciarCNX

End Sub


Function IniciarCNX() As Boolean
On Error GoTo skdjskj


dDao.AbrirConexaoUniversal True

IniciarCNX = True
Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
dDao.FechaConexaoUniversal , True
End Sub


