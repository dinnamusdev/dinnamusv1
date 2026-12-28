VERSION 5.00
Begin VB.Form FR_FISCAL_RetornoECF 
   Caption         =   "Retorno ECF"
   ClientHeight    =   3855
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   10740
   LinkTopic       =   "FR_FISCAL_RetornoECF"
   ScaleHeight     =   3855
   ScaleWidth      =   10740
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   9120
      TabIndex        =   1
      Top             =   3360
      Width           =   1455
   End
   Begin VB.TextBox TB_Retorno 
      Height          =   3135
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   120
      Width           =   10455
   End
   Begin VB.Menu mnuRetornoECF 
      Caption         =   "Métodos Retorno ECF"
      Begin VB.Menu mnurRetornarInformacao_ECF_Dauma 
         Caption         =   "Método rRetornarInformacao_ECF_Dauma"
      End
      Begin VB.Menu rRetornarInformaçãoSeparador_ECF_Daruma 
         Caption         =   "Método rRetornarInformaçãoSeparador_ECF_Daruma"
      End
      Begin VB.Menu mnurLerAliquotas_ECF_Daruma 
         Caption         =   "Método rLerAliquotas_ECF_Daruma"
      End
      Begin VB.Menu mnurLerMeiosPagto_ECF_Daruma 
         Caption         =   "Método rLerMeiosPagto_ECF_Daruma"
      End
      Begin VB.Menu mnurLerRG_ECF_Daruma 
         Caption         =   "Método rLerRG_ECF_Daruma"
      End
      Begin VB.Menu mnurLerCNF_ECF_Daruma 
         Caption         =   "Método rLerCNF_ECF_Daruma"
      End
      Begin VB.Menu mnurLerDecimais_ECF_Daruma 
         Caption         =   "Método rLerDecimais_ECF_Daruma"
      End
      Begin VB.Menu mnurLerDecimaisInt_ECF_Daruma 
         Caption         =   "Método rLerDecimaisInt_ECF_Daruma"
      End
      Begin VB.Menu mnurLerDecimaisStr_ECF_Daruma 
         Caption         =   "Método rLerDecimaisStr_ECF_Daruma"
      End
      Begin VB.Menu mnurDataHoraImpressora_ECF_Daruma 
         Caption         =   "Método rDataHoraImpressora_ECF_Daruma"
      End
      Begin VB.Menu mnurCompararDataHora_ECF_Daruma 
         Caption         =   "Método rCompararDataHora_ECF_Daruma"
      End
      Begin VB.Menu mnurVerificarImpressoraLigada_ECF_Daruma 
         Caption         =   "Método rVerificarImpressoraLigada_ECF_Daruma"
      End
      Begin VB.Menu mnurVerificarReducaoZ_ECF_Daruma 
         Caption         =   "Método rVerificarReducaoZ_ECF_Daruma"
      End
      Begin VB.Menu mnurRetornarDadosReducaoZ_ECF_Daruma 
         Caption         =   "Método rRetornarDadosReducaoZ_ECF_Daruma"
      End
      Begin VB.Menu mnurTipoUltimoDocumentoInt_ECF_Daruma 
         Caption         =   "Método rTipoUltimoDocumentoInt_ECF_Daruma"
      End
      Begin VB.Menu mnurTipoUltimoDocumentoStr_ECF_Daruma 
         Caption         =   "Método rTipoUltimoDocumentoStr_ECF_Daruma"
      End
      Begin VB.Menu mnurUltimoCMDEnviado_ECF_Daruma 
         Caption         =   "Método rUltimoCMDEnviado_ECF_Daruma"
      End
      Begin VB.Menu mnurMinasLegal_ECF_Daruma 
         Caption         =   "Método rMinasLegal_ECF_Daruma"
      End
      Begin VB.Menu mnurCMEfetuarCalculo_ECF_Daruma 
         Caption         =   "Método rCMEfetuarCalculo_ECF_Daruma"
      End
      Begin VB.Menu mnurRetornarVendaBruta_ECF_Daruma 
         Caption         =   "Método rRetornarVendaBruta_ECF_Daruma"
      End
      Begin VB.Menu mnurRetornarVendaLiquida_ECF_Daruma 
         Caption         =   "Método rRetornarVendaLiquida_ECF_Daruma"
      End
      Begin VB.Menu mnurInfoCNF_ECF_Daruma 
         Caption         =   "Método rInfoCNF_ECF_Daruma"
      End
      Begin VB.Menu mnurCF 
         Caption         =   "Retorno Cupom Fiscal"
         Begin VB.Menu mnurCFSaldoAPagar_ECF_Daruma 
            Caption         =   "Método rCFSaldoAPagar_ECF_Daruma"
         End
         Begin VB.Menu mnurCFSubTotal_ECF_Daruma 
            Caption         =   "Método rCFSubTotal_ECF_Daruma"
         End
         Begin VB.Menu mnurCFVerificarStatus_ECF_Daruma 
            Caption         =   "Método rCFVerificarStatus_ECF_Daruma"
         End
         Begin VB.Menu mnurCFVerificarStatusStr_ECF_Daruma 
            Caption         =   "Método rCFVerificarStatusStr_ECF_Daruma"
         End
         Begin VB.Menu mnurCFVerificarStatusInt_ECF_Daruma 
            Caption         =   "Método rCFVerificarStatusInt_ECF_Daruma"
         End
      End
   End
   Begin VB.Menu msnuStatus 
      Caption         =   "Métodos Status"
      Begin VB.Menu mnurStatusImpressora_ECF_Daruma 
         Caption         =   "Método rStatusImpressora_ECF_Daruma"
      End
      Begin VB.Menu mnurStatusImpressoraBinario 
         Caption         =   "Método rStatusImpressoraBinario_ECF_Daruma"
      End
      Begin VB.Menu mnurConsultaStatusImpressoraStr 
         Caption         =   "Método rConsultaStatusImpressoraStr_ECF_Daruma"
      End
      Begin VB.Menu mnurConsultaStatusImpressoraInt 
         Caption         =   "Método rConsultaStatusImpressoraInt_ECF_Daruma"
      End
      Begin VB.Menu mnurStatusUltimoCmd_ECF_Daruma 
         Caption         =   "Método rStatusUltimoCmd_ECF_Daruma"
      End
      Begin VB.Menu mnurStatusUltimoCmdStr_ECF_Daruma 
         Caption         =   "Método rStatusUltimoCmdStr_ECF_Daruma"
      End
      Begin VB.Menu mnurStatusUltimoCmdInt_ECF_Daruma 
         Caption         =   "Método rStatusUltimoCmdInt_ECF_Daruma"
      End
      Begin VB.Menu mnurInfoEstendida_ECF_Daruma 
         Caption         =   "Método rInfoEstendida_ECF_Daruma"
      End
      Begin VB.Menu mnurInfoEstendida1_ECF_Daruma 
         Caption         =   "Método rInfoEstendida1_ECF_Daruma"
      End
      Begin VB.Menu mnurInfoEstendida2_ECF_Daruma 
         Caption         =   "Método rInfoEstendida2_ECF_Daruma"
      End
      Begin VB.Menu mnurInfoEstendida3_ECF_Daruma 
         Caption         =   "Método rInfoEstendida3_ECF_Daruma"
      End
      Begin VB.Menu mnurInfoEstendida4_ECF_Daruma 
         Caption         =   "Método rInfoEstendida4_ECF_Daruma"
      End
      Begin VB.Menu mnurInfoEstendida5_ECF_Daruma 
         Caption         =   "Método rInfoEstendida5_ECF_Daruma"
      End
      Begin VB.Menu mnurRGVerificarStatus_ECF_Daruma 
         Caption         =   "Método rRGVerificarStatus_ECF_Daruma"
      End
   End
   Begin VB.Menu mnuEspeciais 
      Caption         =   "Métodos Especiais"
      Begin VB.Menu mnueBuscarPortaVelocidade_ECF_Daruma 
         Caption         =   "Método eBuscarPortaVelocidade_ECF_Daruma"
      End
      Begin VB.Menu mnueVerificarVersaoDLL_Daruma 
         Caption         =   "Método eVerificarVersaoDLL_Daruma"
      End
      Begin VB.Menu mnueRetornarPortasCOM 
         Caption         =   "Método eRetornarPortasCOM_ECF_Daruma"
      End
      Begin VB.Menu eRetornarAvisoErroUltimoCMD 
         Caption         =   "Método eRetornarAvisoErroUltimoCMD_ECF_Daruma"
      End
      Begin VB.Menu interpretarretorno 
         Caption         =   "Método eInterpretarRetorno_ECF_Daruma"
      End
      Begin VB.Menu interpretaerro 
         Caption         =   "Método eInterpretarErro_ECF_Daruma"
      End
      Begin VB.Menu interpretaaviso 
         Caption         =   "Método eInterpretarAviso_ECF_Daruma"
      End
   End
   Begin VB.Menu principalConfig 
      Caption         =   "Relatório de configução"
      Begin VB.Menu mnuiRelatorioConfiguracao 
         Caption         =   "Método iRelatorioConfiguracao_ECF_Daruma"
      End
   End
End
Attribute VB_Name = "FR_FISCAL_RetornoECF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub iRelatorioConfiguracao_Click()

iRetorno = iRelatorioConfiguracao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub Command1_Click()

End Sub

Private Sub eRetornarAvisoErroUltimoCMD_Click()
Dim Str_Msg_NumErro As String
Dim Str_Msg_NumAviso As String

Str_Msg_NumErro = Space(300)
Str_Msg_NumAviso = Space(300)

iRetorno = eRetornarAvisoErroUltimoCMD_ECF_Daruma(Str_Msg_NumAviso, Str_Msg_NumErro)

DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


   TB_Retorno.Text = Clear
   TB_Retorno.Text = "Mensagem Erro = " + Str_Msg_NumErro + "Mensagem Aviso = " + Str_Msg_NumAviso
                              
End Sub

Private Sub interpretaaviso_Click()
FR_FISCAL_iInterpretarAviso_ECF_Daruma.Show

End Sub

Private Sub interpretaerro_Click()
FR_FISCAL_eInterpretarErro_ECF_Daruma.Show

End Sub

Private Sub interpretarretorno_Click()
Dim stri_indice, str_msgretorno As String

FR_FISCAL_iInterpretarRetorno_ECF_Daruma.Show


End Sub

Private Sub mnueBuscarPortaVelocidade_ECF_Daruma_Click()
Dim Str_PortaSerial As String
Dim Str_Velocidade As String
Dim Mensagem As String

Str_Velocidade = Space(100)
Str_PortaSerial = Space(100)

iRetorno = eBuscarPortaVelocidade_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

If (iRetorno = 1) Then

iRetorno = regRetornaValorChave_DarumaFramework("ECF", "PortaSerial", Str_PortaSerial)
iRetorno = regRetornaValorChave_DarumaFramework("ECF", "Velocidade", Str_Velocidade)

Mensagem = "Porta Serial encontrada =  " + Str_PortaSerial
Mensagem = Mensagem + "Velocidade = " + Str_Velocidade
TB_Retorno.Text = Mensagem

End If


End Sub

Private Sub mnueRetornarPortasCOM_Click()
Dim Str_Porta As String
        Str_Porta = Space(200)
        
        iRetorno = eRetornarPortasCOM_ECF_Daruma(Str_Porta)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
        TB_Retorno.Text = "Portas COM: " + Str_Porta
End Sub

Private Sub mnueVerificarVersaoDLL_Daruma_Click()
Dim Str_Versao As String

        Str_Versao = Space(10)
        
iRetorno = eVerificarVersaoDLL_Daruma(Str_Versao)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

TB_Retorno.Text = "Versão da DLL: " + Str_Versao

End Sub

Private Sub mnuiRelatorioConfiguracao_Click()

iRetorno = iRelatorioConfiguracao_ECF_Daruma()

DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub mnurCFSaldoAPagar_ECF_Daruma_Click()
Dim Str_Retorno  As String
    
    Str_Retorno = Space(12)
    
    iRetorno = rCFSaldoAPagar_ECF_Daruma(Str_Retorno)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    
    TB_Retorno.Text = "Saldo a Pagar: " + Str_Retorno
    
End Sub

Private Sub mnurCFSubTotal_ECF_Daruma_Click()
Dim Str_Retorno As String

    Str_Retorno = Space(12)
    
    iRetorno = rCFSubTotal_ECF_Daruma(Str_Retorno)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    
    TB_Retorno.Text = "Subtotal: " + Str_Retorno
    
End Sub

Private Sub mnurCFVerificarStatus_ECF_Daruma_Click()
Dim s_Retorno, trat_retorno As String
Dim i_Retorno As Integer
    
s_Retorno = Space(2)
'i_Retorno = Space(12)
's_Retorno = Null
'i_Retorno = Null


    iRetorno = rCFVerificarStatus_ECF_Daruma(s_Retorno, i_Retorno)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    
    Select Case i_Retorno
    Case 1
    trat_retorno = "CF em Registro de Item"
    Case 0
    trat_retorno = "CF Fechado"
    Case 2
    trat_retorno = "CF em Totalização"
    Case 3
    trat_retorno = "CF em Pagamento"
    Case 4
    trat_retorno = "CF em Finalização"
    End Select
    
    
    
    TB_Retorno.Text = "Status Cupom String: " + trat_retorno + " " & Chr(13) & Chr(10) + "Status Cupom Inteiro: " + (CStr(i_Retorno)) + " " & Chr(13) & Chr(10)
        
End Sub

Private Sub mnurCFVerificarStatusInt_ECF_Daruma_Click()
TB_Retorno.Text = Clear
Dim trat_retorno As String
Dim i_Retorno As Integer

i_Retorno = 0
    
iRetorno = rCFVerificarStatusInt_ECF_Daruma(i_Retorno)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
TB_Retorno.Text = "Status Cupom Inteiro: " + (CStr(i_Retorno)) + " " & Chr(13) & Chr(10)
End Sub

Private Sub mnurCFVerificarStatusStr_ECF_Daruma_Click()
TB_Retorno.Text = Clear
Dim s_Retorno As String
s_Retorno = Space(2)

iRetorno = rCFVerificarStatusStr_ECF_Daruma(s_Retorno)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

TB_Retorno.Text = s_Retorno + " " & Chr(13) & Chr(10)
End Sub

Private Sub mnurCMEfetuarCalculo_ECF_Daruma_Click()
Dim iss_calc, icms_calc As String
iss_calc = Space(13)
icms_calc = Space(13)

iRetorno = rCMEfetuarCalculo_ECF_Daruma(iss_calc, icms_calc)
If (iRetorno <> 1) Then
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
Else
MsgBox ("Total de ISSQN = " + iss_calc)
MsgBox ("Total de ICMS = " + icms_calc)
End If

End Sub

Private Sub mnurCompararDataHora_ECF_Daruma_Click()
Dim iDiferenca As Integer
TB_Retorno.Text = Clear
iRetorno = rCompararDataHora_ECF_Daruma(iDiferenca)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
TB_Retorno.Text = CStr(iDiferenca)
End Sub

Private Sub mnurConsultaStatusImpressoraInt_Click()
Dim Int_Retorno As Long
Dim Int_Indice As Long
Dim Str_Indice As String

      Str_Indice = InputBox("Entre com o índice desejado:", "DarumaFramework", "1")
      Int_Indice = CLng(Str_Indice)
      If (Str_Indice = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Stop
        
        Else
          iRetorno = rConsultaStatusImpressoraInt_ECF_Daruma(Int_Indice, Int_Retorno)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          TB_Retorno.Text = "Status Impressora Inteiro: " + CStr(Int_Retorno)
       End If
          
End Sub

Private Sub mnurConsultaStatusImpressoraStr_Click()
Dim Str_Retorno As String
Dim Str_Indice As String

        Str_Retorno = Space(70)
        Str_Indice = InputBox("Entre com o índice desejado:", "DarumaFramework", "1")

      If (Str_Indice = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Stop
        
        Else
        
          iRetorno = rConsultaStatusImpressoraStr_ECF_Daruma(Str_Indice, Str_Retorno)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          TB_Retorno.Text = "Status Impressora String: " + Str_Retorno
       End If
          
End Sub

Private Sub mnurDataHoraImpressora_ECF_Daruma_Click()
Dim Str_Data As String
Dim Str_Hora As String

        Str_Data = Space(10)
        Str_Hora = Space(10)

        iRetorno = rDataHoraImpressora_ECF_Daruma(Str_Data, Str_Hora)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = "Data: " + Str_Data + " Hora: " + Str_Hora
End Sub

Private Sub mnurInfoCNF_ECF_Daruma_Click()
Dim sInfoo As String
sInfoo = String(662, 0)

    iRetorno = rInfoCNF_ECF_Daruma(sInfoo)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    TB_Retorno.Text = sInfoo

End Sub

Private Sub mnurInfoEstendida_ECF_Daruma_Click()
Dim Str_Info As String
Dim Int_Info As Long
Dim Str_Input As String

        Str_Info = Space(35)
        Str_Input = InputBox("Digite a Informação que deseja Receber:", "Daruma DLL Framework", "1")
        
        Int_Info = CLng(Str_Input)
        
        iRetorno = rInfoEstentida_ECF_Daruma(Int_Info, Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        
        TB_Retorno.Text = "Int Resposta Estendida: " + Str_Info

End Sub

Private Sub mnurInfoEstendida1_ECF_Daruma_Click()
Dim Str_Info As String
        Str_Info = Space(30)

        iRetorno = rInfoEstentida1_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = "Daruma Resposta Estendida1: " + Str_Info

End Sub

Private Sub mnurInfoEstendida2_ECF_Daruma_Click()
Dim Str_Info As String

        Str_Info = Space(30)

        iRetorno = rInfoEstentida2_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = "Daruma Resposta Estendida2: " + Str_Info
End Sub

Private Sub mnurInfoEstendida3_ECF_Daruma_Click()
Dim Str_Info As String

        Str_Info = Space(30)

        iRetorno = rInfoEstentida3_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = "Daruma Resposta Estendida3: " + Str_Info
End Sub

Private Sub mnurInfoEstendida4_ECF_Daruma_Click()
Dim Str_Info As String

        Str_Info = Space(30)

        iRetorno = rInfoEstentida4_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = "Daruma Resposta Estendida4: " + CStr(Str_Info)
End Sub

Private Sub mnurInfoEstendida5_ECF_Daruma_Click()
Dim Str_Info As String
        Str_Info = Space(30)

        iRetorno = rInfoEstentida5_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = "Daruma Resposta Estendida5: " + Str_Info
End Sub

Private Sub mnurLerAliquotas_ECF_Daruma_Click()
 Dim Str_Aliquotas As String
 
        Str_Aliquotas = Space(150)

        iRetorno = rLerAliquotas_ECF_Daruma(Str_Aliquotas)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = Str_Aliquotas
End Sub

Private Sub mnurLerCNF_ECF_Daruma_Click()
Dim Str_CNF As String

        Str_CNF = Space(320)
        
        iRetorno = rLerCNF_ECF_Daruma(Str_CNF)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
        TB_Retorno.Text = Str_CNF
End Sub

Private Sub mnurLerDecimais_ECF_Daruma_Click()
    Dim Str_Quantidade As String
    Dim Str_Valor As String
    Dim Int_Qtd As Long
    Dim Int_Vlr As Long

        Str_Qtd = Space(3)
        Str_Vlr = Space(3)
        Int_Qtd = 0
        Int_Vlr = 0
        

        iRetorno = rLerDecimais_ECF_Daruma(Str_Qtd, Str_Vlr, Int_Qtd, Int_Vlr)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        TB_Retorno.Text = "  Quantidade: " + CStr(Int_Qtd) + "  Valor: " + CStr(Int_Vlr)

End Sub

Private Sub mnurLerDecimaisInt_ECF_Daruma_Click()
Dim iQtd As Long
Dim iVlr As Long

iQtd = 0
iVlr = 0
        
TB_Retorno.Text = Clear
iRetorno = rLerDecimaisInt_ECF_Daruma(iQtd, iVlr)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
TB_Retorno.Text = CStr(iQtd) + CStr(iVlr)
End Sub

Private Sub mnurLerDecimaisStr_ECF_Daruma_Click()
Dim Str_Quantidade As String
Dim Str_Valor As String

Str_Quantidade = Space(3)
Str_Valor = Space(3)

TB_Retorno.Text = Clear

iRetorno = rLerDecimaisStr_ECF_Daruma(Str_Quantidade, Str_Valor)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
TB_Retorno.Text = "  Quantidade: " + Str_Quantidade + "  Valor: " + Str_Valor
End Sub

Private Sub mnurRetornarVendaLiquida_ECF_Daruma_Click()
Dim Str_venda_liquida As String
Str_venda_liquida = Space(18)

TB_Retorno.Text = Clear
iRetorno = rRetornarVendaLiquida_ECF_Daruma(Str_venda_liquida)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
TB_Retorno.Text = Str_venda_liquida
End Sub

Private Sub mnurRGVerificarStatus_ECF_Daruma_Click()
Dim Str_StatusRelGerencial As String
Dim trat_retorno As String
Str_StatusRelGerencial = Space(1)

iRetorno = rRGVerificarStatus_ECF_Daruma(Str_StatusRelGerencial)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

Select Case Str_StatusRelGerencial
    Case "0"
    trat_retorno = "RG Fechado"
    Case "1"
    trat_retorno = "RG Aberto"
    End Select
       
    
TB_Retorno.Text = "Status Relatorio Gerencial: " + Str_StatusRelGerencial + " - " + trat_retorno

End Sub

Private Sub mnurStatusUltimoCmdInt_ECF_Daruma_Click()
Dim Int_Erro As Long
Dim Int_Aviso As Long

Int_Erro = 0
Int_Aviso = 0
        
iRetorno = rStatusUltimoCmdInt_ECF_Daruma(Int_Erro, Int_Aviso)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
TB_Retorno.Text = Clear
        
TB_Retorno.Text = TB_Retorno.Text + "Status Inteiro Erro: " + CStr(Int_Erro) + " " & Chr(13) & Chr(10)
TB_Retorno.Text = TB_Retorno.Text + "Status Inteiro Aviso: " + CStr(Int_Aviso) + " " & Chr(13) & Chr(10)
End Sub

Private Sub mnurStatusUltimoCmdStr_ECF_Daruma_Click()
Dim Str_Erro As String
Dim Str_Aviso As String
 
Str_Erro = Space(3)
Str_Aviso = Space(3)

iRetorno = rStatusUltimoCmdStr_ECF_Daruma(Str_Erro, Str_Aviso)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
TB_Retorno.Text = Clear
        
TB_Retorno.Text = TB_Retorno.Text + "Status String Erro: " + Str_Erro + " " & Chr(13) & Chr(10)
TB_Retorno.Text = TB_Retorno.Text + "Status String Aviso: " + Str_Aviso + " " & Chr(13) & Chr(10)
End Sub


Private Sub rRetornarInformaçãoSeparador_ECF_Daruma_Click()
FR_FISCAL_rRetornarInformaçãoSeparador_ECF_Daruma.Show
End Sub

Private Sub mnurLerMeiosPagto_ECF_Daruma_Click()
 Dim Str_Pagamentos As String
        Str_Pagamentos = Space(330)
        iRetorno = rLerMeiosPagto_ECF_Daruma(Str_Pagamentos)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = Str_Pagamentos
End Sub

Private Sub mnurLerRG_ECF_Daruma_Click()
 Dim Str_RG As String
        Str_RG = Space(360)
        iRetorno = rLerRG_ECF_Daruma(Str_RG)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = Str_RG
End Sub

Private Sub mnurRetornarDadosReducao_ECF_Daruma_Click()
Dim Str_DadosReducaoZ As String

        Str_DadosReducaoZ = Space(1170)
        iRetorno = rRetornarDadosReducaoZ_ECF_Daruma(Str_DadosReducaoZ)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = Str_DadosReducaoZ
End Sub

Private Sub mnurMinasLegal_ECF_Daruma_Click()
Dim Str_Retorno As String
    Str_Retorno = Space(34)
    
    iRetorno = rMinasLegal_ECF_Daruma(Str_Retorno)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    
    TB_Retorno.Text = Str_Retorno
    
End Sub

Private Sub mnurRetornarDadosReducaoZ_ECF_Daruma_Click()
Dim Str_Informacao As String
    Str_Informacao = Space(1200)
    
    iRetorno = rRetornarDadosReducaoZ_ECF_Daruma(Str_Informacao)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    TB_Retorno.Text = Str_Informacao
    
End Sub

Private Sub mnurRetornarInformacao_ECF_Dauma_Click()
FR_FISCAL_rRetornarInformacao_ECF_Daruma.Show
End Sub


Private Sub mnurRetornarVendaBruta_ECF_Daruma_Click()
Dim Str_venda_bruta As String

Str_venda_bruta = Space(18)

iRetorno = rRetornarVendaBruta_ECF_Daruma(Str_venda_bruta)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

TB_Retorno.Text = Str_venda_bruta

End Sub

Private Sub mnurStatusImpressora_ECF_Daruma_Click()
 Dim Str_Status As String
 Dim Int_Status As Integer
 
        Str_Status = Space(20)

        iRetorno = rStatusImpressora_ECF_Daruma(Str_Status)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = "Status Impressora: " + Str_Status
        
End Sub

Private Sub mnurStatusImpressoraBinario_Click()
Dim Str_StatusBin As String
        Str_StatusBin = Space(20)

        iRetorno = rStatusImpressoraBinario_ECF_Daruma(Str_StatusBin)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = Str_StatusBin
End Sub

Private Sub mnurStatusUltimoCmd_ECF_Daruma_Click()
 Dim Str_Erro As String
 Dim Str_Aviso As String
 Dim Int_Erro As Long
 Dim Int_Aviso As Long
 
        Str_Erro = Space(3)
        Str_Aviso = Space(3)
        Int_Erro = 0
        Int_Aviso = 0
        

        iRetorno = rStatusUltimoCmd_ECF_Daruma(Str_Erro, Str_Aviso, Int_Erro, Int_Aviso)
        'iRetorno = rStatusUltimoCmdStr_ECF_Daruma(Str_Erro, Str_Aviso)
        'iRetorno = rStatusUltimoCmdInt_ECF_Daruma(Int_Erro, Int_Aviso)
        
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
        TB_Retorno.Text = Clear
        
        TB_Retorno.Text = TB_Retorno.Text + "Status String Erro: " + Str_Erro + " " & Chr(13) & Chr(10)
        TB_Retorno.Text = TB_Retorno.Text + "Status String Aviso: " + Str_Aviso + " " & Chr(13) & Chr(10)
        'TB_Retorno.Text = TB_Retorno.Text + "Status Inteiro Erro: " + CStr(Int_Erro) + " " & Chr(13) & Chr(10)
        'TB_Retorno.Text = TB_Retorno.Text + "Status Inteiro Aviso: " + CStr(Int_Aviso) + " " & Chr(13) & Chr(10)
        
End Sub

Private Sub mnurTipoUltimoDocumentoInt_ECF_Daruma_Click()
Dim Int_Retorno As String
                
        Int_Retorno = Space(2)
        iRetorno = rTipoUltimoDocumentoInt_ECF_Daruma(Int_Retorno)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        TB_Retorno.Text = Int_Retorno

End Sub

Private Sub mnurTipoUltimoDocumentoStr_ECF_Daruma_Click()
Dim Str_Retorno As String
        Str_Retorno = Space(3)
        
        iRetorno = rTipoUltimoDocumentoStr_ECF_Daruma(Str_Retorno)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        TB_Retorno.Text = Str_Retorno
        
End Sub

Private Sub mnurUltimoCMDEnviado_ECF_Daruma_Click()
Dim Str_Comando As String
        Str_Comando = Space(100)
        
        iRetorno = rUltimoCMDEnviado_ECF_Daruma(Str_Comando)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
        TB_Retorno.Text = "Método usado: " + Str_Comando
End Sub

Private Sub mnurVerificarImpressoraLigada_ECF_Daruma_Click()
iRetorno = rVerificarImpressoraLigada_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        If iRetorno = "1" Then

            TB_Retorno.Text = "1 - Impressora Ligada."
        Else
            TB_Retorno.Text = "0 - Impressora Desligada."
        End If
        
End Sub

Private Sub mnurVerificarReducaoZ_ECF_Daruma_Click()
Dim Str_ZPendente As String
        Str_ZPendente = Space(1)

        iRetorno = rVerificarReducaoZ_ECF_Daruma(Str_ZPendente)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        If Str_ZPendente = "1" Then
            TB_Retorno.Text = Str_ZPendente + " - Redução Z Pendente."
        Else
            TB_Retorno.Text = Str_ZPendente + " - Redução Z Não Pendente."
        End If
        
End Sub

