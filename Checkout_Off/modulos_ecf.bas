Attribute VB_Name = "Module4"
Public Sub Checkout_LeituraX(Optional bAbrirPorta As Boolean)
On Error GoTo asksadjkas

'Me.Caption = "Leitura X"

If MsgBox("Confirma a Emissão da LEITURA X ?", vbYesNo, "Leitura X") = vbYes Then
    If vECF = "Bematech MP20 FII" Then
        nRet = Bematech_FI_LeituraX()
        ' Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    
    ElseIf vECF = "Bematech MP20 FI" Then
        Dim iRetorno As Integer
        Dim sBuffer As String
        
        iRetorno = IniPortaStr(Trim(Form1.lojaAtual.Recordset!Porta))
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de abrir porta" & Trim(Form1.lojaAtual.Recordset!Porta), vbInformation, "Bematech"
        End If
        sBuffer = Chr(27) + "|06|" + Chr(27)
        iRetorno = FormataTX(sBuffer)
        nRet = B_MensagemErro(iRetorno, sBuffer)
        iRetorno = FechaPorta()
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
        End If
    
    ElseIf vECF = "Corisco" Then
        Dim cLeituraX As String
        Dim cMens As String

        status = CTV3.LeituraX("0", cLeituraX, cMens)
        MsgBox cLeituraX
          
    ElseIf vECF = "SWEDA MFD STxxxx" Then
        
        If bAbrirPorta Then
           ECF_AbrePortaSerial
        End If
        If MsgBox("Essa é a abertura inicial do caixa fiscal?", vbQuestion + vbYesNo) = vbYes Then
           ECF_AberturaDoDia "", ""
        Else
            djkas = ECF_LeituraX()
        End If
        
        If bAbrirPorta Then
           ECF_FechaPortaSerial
        End If

    ElseIf vECF = "Daruma" Then
        
        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_LeituraX
        nRet3 = Daruma_FI_FechaPortaSerial
    
    End If
End If
Exit Sub
asksadjkas:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Checkout_reducaoZ(Optional bAbrirPorta As Boolean)
On Error GoTo sdsdajsdhasj

'Me.Caption = "Redução Z"

If MsgBox("Confirma a Emissão da REDUÇÃO Z ?", vbYesNo, "Redução Z") = vbYes Then
    If vECF = "Bematech MP20 FII" Then
        nRet = Bematech_FI_ReducaoZ("", "")
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    ElseIf vECF = "Bematech MP20 FI" Then
        Dim iRetorno As Integer
        Dim sBuffer As String
        iRetorno = IniPortaStr(Trim(Form1.lojaAtual.Recordset!Porta))
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de abrir porta" & Trim(Form1.lojaAtual.Recordset!Porta), vbInformation, "Bematech"
        End If
        sBuffer = Chr(27) + "|05|" & Format(date, "ddMMyy") & Format(Time, "hhmmss") & "|" + Chr(27)
        iRetorno = FormataTX(sBuffer)
        nRet = B_MensagemErro(iRetorno, sBuffer)
        iRetorno = FechaPorta()
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
        End If
    
    ElseIf vECF = "Corisco" Then
        Dim cREducaoZ As String
        Dim cMens  As String
        status = CTV3.FecharECF("1", cREducaoZ, cMens)
        MsgBox cREducaoZ
    
    ElseIf vECF = "SWEDA MFD STxxxx" Then
    
        If bAbrirPorta Then
           ECF_AbrePortaSerial
        End If
        ret = ECF_ReducaoZ(Format(date, "dd/mm/yyyy"), Format(date, "hh:mm:ss"))
        ECF_FechamentoDoDia
    
    ElseIf vECF = "Daruma" Then

        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_ReducaoZ(Format(date, "ddmmyy"), Format(Time, "hhmmss"))
        nRet3 = Daruma_FI_FechaPortaSerial

    End If
End If
Exit Sub
sdsdajsdhasj:
MsgBox Err.Description
Resume Next
End Sub


Public Sub Checkout_CancelaCupomFiscal()
On Error GoTo asksadjkas

'Me.Caption = "Cancelamento de Cupom Fiscal"

If MsgBox("Confirma o Cancelamento do ultimo cupom fiscal?", vbYesNo, "Cupom Fiscal") = vbYes Then
  If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
     nRet = Bematech_FI_CancelaCupom()
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
     
  If iRetorno = 0 Then
     MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
  End If
     
     
  ElseIf vECF = "Corisco" Then
            Dim T As String
            Dim status As String
            T = ""
          status = CTV3.CancelarCupom("0", T)
  ElseIf vECF = "Daruma" Then

        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_CancelaCupom
        nRet3 = Daruma_FI_FechaPortaSerial
        
  ElseIf vECF = "NCR" Then
           nRet = NCR_AbrePortaSerial()
           nRet = NCR_CancelarUltimoCupomFiscal()
   If iRetorno = 0 Then
      MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
   End If
        
  End If
End If
Exit Sub
asksadjkas:
MsgBox Err.Description
Resume Next
End Sub

