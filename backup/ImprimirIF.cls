VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ImprimirIF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Dim Result%
Dim msg$
Dim resp As String
Dim da%
Dim D As Integer

Public Sub IdentificaConsumidor(TipoImpressora As String, fcMensagem As String, fcCodOrcamento As String)
Dim resp As String
Dim texto As String

If TipoImpressora = "Bematech MP20 FII" Then
    
ElseIf TipoImpressora = "Daruma" Then
    
    resp = String(MAXRESP, 0)
    texto = Space$(252)
    
    Mid(texto, 1) = fcMensagem
    Mid(texto, 85) = "Nota de Venda Nº " & fcCodOrcamento
    Mid(texto, 155) = ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<"
    If DAR_IdentConsum(texto, Asc("1")) = -1 Then
       MostraErro ("Fim da Nota Retornou ")
    ElseIf DAR_Resposta(resp, MAXRESP) = -1 Then
           MostraErro ("DAR_Resposta retornou ")
    End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
Public Sub FechaCupom(TipoImpressora As String, fcMensagem As String)
Dim resp As String
Dim texto As String

If TipoImpressora = "Bematech MP20 FII" Then

   retorno = Bematech_FI_TerminaFechamentoCupom(fcMensagem)
   Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then
  
   resp = String(MAXRESP, 0)
   If DAR_FechaCupom(fcMensagem, Asc("1")) = -1 Then
      MostraErro ("Fechamento retornou ")
   ElseIf DAR_Resposta(resp, MAXRESP) = -1 Then
          MostraErro ("DAR_Resposta retornou ")
   End If
     
   Result = DAR_FechaSerial()
   Aberto = False
   If Result = -1 Then
      msg$ = "FechaSerial retornou " + Str$(Result)
      MsgBox msg
   End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
Public Sub FormasPagamento(TipoImpressora As String, pgLetra As String, pgTotal As String, pgNomeForma As String)
Dim resp As String

If TipoImpressora = "Bematech MP20 FII" Then

    Dim pgValorInt As String
    
    If Int(pgTotal) = pgTotal Then
        pgValorInt = Int(pgTotal) & "00"
    Else
        pgValorInt = tiraVirgula(Format(pgTotal, "###.00"))
    End If
    
    retorno = Bematech_FI_EfetuaFormaPagamento(pgNomeForma, pgValorInt)
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then
    
    resp = String(MAXRESP, 0)
    If DAR_DescFormPag(Asc(pgLetra), pgTotal, pgNomeForma, Asc("1")) = -1 Then
       MostraErro ("A Forma de Pagamento Retornou " & pgNomeForma & "  " & pgTotal & "  ")
    End If
    If DAR_Status > 0 Then
       If DAR_Resposta(resp, MAXRESP) = -1 Then
          MostraErro ("DAR_Resposta retornou ")
       End If
    End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
Public Sub Totaliza(TipoImpressora As String, txtValorDesc As String, txAcrescimoDesconto As String, txTipoAcrescimoDesconto As String)
Dim resp As String

If TipoImpressora = "Bematech MP20 FII" Then

    retorno = Bematech_FI_IniciaFechamentoCupom(txAcrescimoDesconto, txTipoAcrescimoDesconto, IIf(Len(Trim(txtValorDesc)) = 0, "0", tiraVirgula(Format(txtValorDesc, "###.00"))))
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
    
ElseIf TipoImpressora = "Daruma" Then
Dim ValorDEsc As String
    
    resp = String(MAXRESP, 0)
    D = Asc("0") + "1"
 
    ValorDEsc = IIf(Len(Trim(txtValorDesc) = 0) = True, "0", txtValorDesc)
    
    If DAR_Totaliza(D, tiraVirgula(Format(ValorDEsc, "###.00")), Asc("1")) = -1 Then
       MostraErro ("Totalização retornou ")
    End If
    
    If DAR_Status > 0 Then
        If DAR_Resposta(resp, MAXRESP) = -1 Then
            MostraErro ("DAR_Resposta retornou ")
        End If
    End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
Public Sub LeituraX(TipoImpressora As String)
If TipoImpressora = "Bematech MP20 FII" Then

    nRet = Bematech_FI_LeituraX()
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then

         Dim resp As String
         Dim cPorta As String
         resp = String(MAXRESP, 0)
         
         cPorta = Form1.lojaAtual.Recordset!Porta
         If AbreComm(cPorta) = False Then
            MostraErro ("Abertura da Serial Retornou ")
         End If
         
         If DAR_AbreX(Asc("1")) = -1 Then
            MostraErro ("AbreX retornou ")
         ElseIf DAR_Resposta(resp, MAXRESP) = -1 Then
                MostraErro ("DAR_Resposta retornou ")
         End If
         
         resp = String(MAXRESP, 0)
         If DAR_FechaX(Asc("1")) = -1 Then
            MostraErro ("FechaX retornou ")
         ElseIf DAR_Resposta(resp, MAXRESP) = -1 Then
                 MostraErro ("DAR_Resposta retornou ")
         End If
         
        Result = DAR_FechaSerial()
        Aberto = False
        If Result = -1 Then
           msg$ = "FechaSerial retornou " + Str$(Result)
           MsgBox msg
        End If

ElseIf TipoImpressora = "NCR" Then

    djkas = NCR_LeituraX()

ElseIf TipoImpressora = "Corisco" Then

    Dim cLeituraX As String
    Dim cMens As String
          
    STATUS = CTV3.LeituraX("0", cLeituraX, cMens)
    MsgBox cLeituraX

Else

End If
End Sub
Public Sub ReducaoZ(TipoImpressora As String)
If TipoImpressora = "Bematech MP20 FII" Then
       
          nRet = Bematech_FI_ReducaoZ("", "")
          Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then

         Dim resp As String, DatHor As String
         
         resp = String(MAXRESP, 0)
         DatHor = InputBox("Data e hora no formato DDMMAAhhmmss", "Data e Hora", Format$(Now, "ddmmyyHhNnSs"))
         If Len(DatHor) <> 12 Then
            Exit Sub
         End If
         
         cPorta = Form1.lojaAtual.Recordset!Porta
         If AbreComm(cPorta) = False Then
            MostraErro ("Abertura da Serial Retornou ")
         End If
         
         If DAR_ReducaoZ(DatHor, Asc("1")) = -1 Then
            MostraErro ("Redução Z retornou ")
         ElseIf DAR_Resposta(resp, MAXRESP) = -1 Then
               MostraErro ("DAR_Resposta retornou ")
         End If
          
             Result = DAR_FechaSerial()
        Aberto = False
        If Result = -1 Then
           msg$ = "FechaSerial retornou " + Str$(Result)
           MsgBox msg
        End If


ElseIf TipoImpressora = "NCR" Then

          ret = NCR_ReducaoZ(Date, Date)

ElseIf TipoImpressora = "Corisco" Then

          Dim cREducaoZ As String
          Dim cMens  As String
          STATUS = CTV3.FecharECF("1", cREducaoZ, cMens)
          MsgBox cREducaoZ

Else

End If
End Sub
Public Sub CancelaItem(TipoImpressora As String, ciNumItem As String)
Dim resp As String
If TipoImpressora = "Bematech MP20 FII" Then

        retorno = Bematech_FI_CancelaItemGenerico(ciNumItem)
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then

        resp = String(MAXRESP, 0)

        If Len(ciNumItem) = 0 Then
            Exit Sub
        End If
        If DAR_CancelaItem(ciNumItem, Asc("1")) = -1 Then
            MostraErro ("CancelaItem retornou ")
        ElseIf DAR_Resposta(resp, MAXRESP) = -1 Then
            MostraErro ("DAR_Resposta retornou ")
        End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
Public Sub VendeItem(TipoImpressora As String, txtAliquota As String, txtValorAliquota As String, txtCodigo As String, txtvalor As String, txtqtde As String, txtDescricao As String, txTipoDesconto As String, txtDesconto As String)
If TipoImpressora = "Bematech MP20 FII" Then

    retorno = Bematech_FI_VendeItem(Left(txtCodigo, 12), Left(txtDescricao, 20), IIf(Len(Trim(txtValorAliquota)) = 0, "1700", tiraVirgula(txtValorAliquota) & "00"), "I", txtqtde, 2, tiraVirgula(CStr(Format(txtvalor, "###,###.00"))), txTipoDesconto, txtDesconto)
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then
    
    If DAR_Desc2Lin13Dig(IIf(txtAliquota = "Nulo", "Ta", txtAliquota), IIf(IsNull(txtCodigo), "01", txtCodigo), Asc("0"), "0", tiraVirgula(CStr(Format(txtvalor, "###,###.00"))), txtqtde, "UN", Left(txtDescricao, 20), Asc("1")) = -1 Then
       MostraErro ("A impressora retornou " & txtDescricao & " - " & txtValorUnitario & " - " & txtqtde & " ")
    End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
Public Sub AbreCupom(TipoImpressora As String, cPorta As String)
If TipoImpressora = "Bematech MP20 FII" Then

    retorno = Bematech_FI_AbreCupom("")
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then

    If AbreComm(Trim(cPorta)) = False Then
       MostraErro ("Abertura da Serial Retornou ")
    End If
    resp = String(20, 0)
    If DAR_AbreCupomFiscal(Asc("1")) = -1 Then
       MostraErro ("Abertura do ECF retornou ")
    End If
    
    MsgCnt = DAR_Status()
    If MsgCnt > 0 Then
       If DAR_Resposta(resp, Len(resp)) = -1 Then
          MostraErro ("Resposta retornou ")
       End If
    End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
Public Sub CancelaCupom(TipoImpressora As String)
If TipoImpressora = "Bematech MP20 FII" Then

     nRet = Bematech_FI_CancelaCupom()
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")

ElseIf TipoImpressora = "Daruma" Then

        resp = String(MAXRESP, 0)
        If DAR_CancelaDoc(Asc("1")) = -1 Then
            MostraErro ("CancelaDoc retornou ")
        ElseIf DAR_Resposta(resp, MAXRESP) = -1 Then
            MostraErro ("DAR_Resposta retornou ")
        End If

ElseIf TipoImpressora = "NCR" Then

Else

End If
End Sub
