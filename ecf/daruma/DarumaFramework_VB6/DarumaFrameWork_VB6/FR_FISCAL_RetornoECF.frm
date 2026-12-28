VERSION 5.00
Begin VB.Form FR_FISCAL_RetornoECF 
   Caption         =   "FR_FISCAL_RetornoECF"
   ClientHeight    =   3720
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   10875
   LinkTopic       =   "FR_FISCAL_RetornoECF"
   ScaleHeight     =   3720
   ScaleWidth      =   10875
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   9240
      TabIndex        =   1
      Top             =   3240
      Width           =   1455
   End
   Begin VB.TextBox TB_Retorno 
      Height          =   3135
      Left            =   0
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   0
      Width           =   10815
   End
   Begin VB.Menu mnuRetornoECF 
      Caption         =   "Métodos Retorno ECF"
      Begin VB.Menu mnurRetornarInformacao_ECF_Dauma 
         Caption         =   "Método rRetornarInformacao_ECF_Dauma"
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
      Begin VB.Menu mnurDataHoraImpressora_ECF_Daruma 
         Caption         =   "Método rDataHoraImpressora_ECF_Daruma"
      End
      Begin VB.Menu mnurVerificarImpressoraLigada_ECF_Daruma 
         Caption         =   "Método rVerificarImpressoraLigada_ECF_Daruma"
      End
      Begin VB.Menu mnurVerificarReducaoZ_ECF_Daruma 
         Caption         =   "Método rVerificarReducaoZ_ECF_Daruma"
      End
      Begin VB.Menu mnurRetornarDadosReducao_ECF_Daruma 
         Caption         =   "Método rRetornarDadosReducao_ECF_Daruma"
      End
   End
   Begin VB.Menu msnuStatus 
      Caption         =   "Métodos Status"
      Begin VB.Menu mnurStatusImpressora_ECF_Daruma 
         Caption         =   "Método rStatusImpressora_ECF_Daruma"
      End
      Begin VB.Menu mnurStatusUltimoCmd_ECF_Daruma 
         Caption         =   "Método rStatusUltimoCmd_ECF_Daruma"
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
   End
   Begin VB.Menu mnuEspeciais 
      Caption         =   "Métodos Especiais"
      Begin VB.Menu mnueBuscarPortaVelocidade_ECF_Daruma 
         Caption         =   "Método eBuscarPortaVelocidade_ECF_Daruma"
      End
      Begin VB.Menu mnueVerificarVersaoDLL_Daruma 
         Caption         =   "Método eVerificarVersaoDLL_Daruma"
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

Private Sub mnueBuscarPortaVelocidade_ECF_Daruma_Click()
   iRetorno = eBuscarPortaVelocidade_ECF_Daruma()
        DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnueVerificarVersaoDLL_Daruma_Click()
Dim Str_Versao As String
Str_Versao = Space(10)
iRetorno = eVerificarVersaoDLL_Daruma(Str_Versao)
DarumaFramework_Mostrar_Retorno_ECF

TB_Retorno.Text = "Versão da DLL: " + Str_Versao

End Sub

Private Sub mnurDataHoraImpressora_ECF_Daruma_Click()
Dim Str_Data, Str_Hora As String
        Str_Data = Space(10)
        Str_Hora = Space(10)

        iRetorno = rDataHoraImpressora_ECF_Daruma(Str_Data, Str_Hora)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = "Data: " + Str_Data + " Hora: " + Str_Hora
End Sub

Private Sub mnurInfoEstendida_ECF_Daruma_Click()
       Dim Str_Info As String
        Dim Int_Info As Integer
        Str_Info = Space(40)

        iRetorno = rInfoEstentida_ECF_Daruma(Int_Info, Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF

        
        TB_Retorno.Text = "Int Resposta Estendida: " + CStr(Int_Info)

End Sub

Private Sub mnurInfoEstendida1_ECF_Daruma_Click()
Dim Str_Info As String
        Str_Info = Space(30)

        iRetorno = rInfoEstentida1_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = "Daruma Resposta Estendida1: " + CStr(Str_Info)

End Sub

Private Sub mnurInfoEstendida2_ECF_Daruma_Click()
Dim Str_Info As String
        Str_Info = Space(30)

        iRetorno = rInfoEstentida2_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = "Daruma Resposta Estendida2: " + CStr(Str_Info)
End Sub

Private Sub mnurInfoEstendida3_ECF_Daruma_Click()
Dim Str_Info As String
        Str_Info = Space(30)

        iRetorno = rInfoEstentida3_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = "Daruma Resposta Estendida3: " + CStr(Str_Info)
End Sub

Private Sub mnurInfoEstendida4_ECF_Daruma_Click()
Dim Str_Info As String
        Str_Info = Space(30)

        iRetorno = rInfoEstentida4_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = "Daruma Resposta Estendida4: " + CStr(Str_Info)
End Sub

Private Sub mnurInfoEstendida5_ECF_Daruma_Click()
Dim Str_Info As String
        Str_Info = Space(30)

        iRetorno = rInfoEstentida5_ECF_Daruma(Str_Info)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = "Daruma Resposta Estendida5: " + CStr(Str_Info)
End Sub

Private Sub mnurLerAliquotas_ECF_Daruma_Click()
 Dim Str_Aliquotas As String
        Str_Aliquotas = Space(100)

        iRetorno = rLerAliquotas_ECF_Daruma(Str_Aliquotas)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = Str_Aliquotas
End Sub

Private Sub mnurLerCNF_ECF_Daruma_Click()
iRetorno = rLerCNF_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnurLerDecimais_ECF_Daruma_Click()
Dim Str_Quantidade, Str_Valor As String
        Dim Int_Quantidade, Int_Valor As Integer

        Str_Quantidade = Space(2)
        Str_Valor = Space(2)

        iRetorno = rLerDecimais_ECF_Daruma(Str_Quantidade, Str_Valor, Int_Quantidade, Int_Valor)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = " String Quantidade: " + Str_Quantidade + "  Valor: " + Str_Valor + Chr(13) + Chr(10) + " Inteiro Quantidade: " + CStr(Int_Quantidade) + "  Valor: " + CStr(Int_Valor)

End Sub

Private Sub mnurLerMeiosPagto_ECF_Daruma_Click()
 Dim Str_Pagamentos As String
        Str_Pagamentos = Space(340)
        iRetorno = rLerMeiosPagto_ECF_Daruma(Str_Pagamentos)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = Str_Pagamentos
End Sub

Private Sub mnurLerRG_ECF_Daruma_Click()
 Dim Str_RG As String
        Str_RG = Space(330)
        iRetorno = rLerRG_ECF_Daruma(Str_RG)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = Str_RG
End Sub

Private Sub mnurRetornarDadosReducao_ECF_Daruma_Click()
Dim Str_DadosReducaoZ As String

        Str_DadosReducaoZ = Space(1170)
        iRetorno = rRetornarDadosReducaoZ_ECF_Daruma(Str_DadosReducaoZ)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = CStr(Str_DadosReducaoZ)
End Sub

Private Sub mnurRetornarInformacao_ECF_Dauma_Click()
FR_FISCAL_rRetornarInformacao_ECF_Daruma.Show
End Sub


Private Sub mnurStatusImpressora_ECF_Daruma_Click()
 Dim Str_Status As String
 Dim Int_Status As Integer
 
        Str_Status = Space(10)

        iRetorno = rStatusImpressora_ECF_Daruma(Str_Status, Int_Status)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = "Status Impressora String: " + Str_Status + "------------ Status Impressora Inteiro:" + CStr(Int_Status)

End Sub

Private Sub mnurStatusUltimoCmd_ECF_Daruma_Click()
 Dim Str_Erro, Str_Aviso As String
        Dim Int_Erro, Int_Aviso As Integer
        Str_Erro = Space(10)
        Str_Aviso = Space(10)

        iRetorno = rStatusUltimoCmd_ECF_Daruma(Str_Erro, Str_Aviso, Int_Erro, Int_Aviso)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = TB_Retorno.Text + "Status String, Erro: " + Str_Erro
        TB_Retorno.Text = TB_Retorno.Text + " Aviso: " + Str_Aviso
        TB_Retorno.Text = TB_Retorno.Text + System.Environment.NewLine + "Status Inteiro, Erro: " + Int_Erro.ToString()
        'TB_Retorno.Text = TB_Retorno.Text + " Aviso: " + Int_Aviso.ToString()
End Sub

Private Sub mnurVerificarImpressoraLigada_ECF_Daruma_Click()
iiRetorno = rVerificarImpressoraLigada_ECF_Daruma()
        DarumaFramework_Mostrar_Retorno_ECF

        'If iRetorno.Equals(1) Then''

            'TB_Retorno.Text = "1 - Im'pressora Ligada."
        'End If
End Sub

Private Sub mnurVerificarReducaoZ_ECF_Daruma_Click()
Dim Str_ZPendente As String
        Str_ZPendente = Space(1)

        iRetorno = rVerificarReducaoZ_ECF_Daruma(Str_ZPendente)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = Str_ZPendente
End Sub

Private Sub Text1_Change()

End Sub
