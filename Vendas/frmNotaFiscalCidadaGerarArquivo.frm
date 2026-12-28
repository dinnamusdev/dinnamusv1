VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmNotaFiscalCidadaGerarArquivo 
   BorderStyle     =   0  'None
   ClientHeight    =   3900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6195
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   3900
   ScaleWidth      =   6195
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Caption         =   "GERAR ARQUIVO (Ato Cotepe 17/04)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   60
      TabIndex        =   4
      Top             =   1200
      Width           =   6135
      Begin MSMask.MaskEdBox mskDataInicial 
         Height          =   315
         Left            =   3060
         TabIndex        =   1
         Top             =   750
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdGerarArquivo 
         Caption         =   "Gerar Arquivo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Left            =   2025
         TabIndex        =   3
         Top             =   1215
         Width           =   1830
      End
      Begin VB.ComboBox Combo1 
         DataField       =   "IMPRESSORAFISCAL"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         ItemData        =   "frmNotaFiscalCidadaGerarArquivo.frx":0000
         Left            =   135
         List            =   "frmNotaFiscalCidadaGerarArquivo.frx":0010
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   750
         Width           =   2865
      End
      Begin MSMask.MaskEdBox mskDataFinal 
         Height          =   315
         Left            =   4440
         TabIndex        =   2
         Top             =   750
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "DATA INICIAL"
         Height          =   225
         Left            =   4425
         TabIndex        =   7
         Top             =   495
         Width           =   1185
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "DATA INICIAL"
         Height          =   225
         Left            =   3045
         TabIndex        =   6
         Top             =   495
         Width           =   1185
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "MODELO ECF"
         Height          =   225
         Left            =   120
         TabIndex        =   5
         Top             =   495
         Width           =   1185
      End
   End
   Begin VB.Image Image1 
      Height          =   3945
      Left            =   -15
      Picture         =   "frmNotaFiscalCidadaGerarArquivo.frx":005D
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   6180
   End
End
Attribute VB_Name = "frmNotaFiscalCidadaGerarArquivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub cmdGerarArquivo_Click()
On Error GoTo skjdksj



If Not IsDate(mskDataInicial) Then
    MsgBox "Data Inicial inválida", vbExclamation
    Exit Sub
End If

If Not IsDate(mskDataFinal) Then
    MsgBox "Data final inválida", vbExclamation
    Exit Sub
End If

If CDate(mskDataFinal) < CDate(mskDataInicial) Then
    MsgBox "A Data Final não pode ser menor que a data inicial", vbExclamation
    Exit Sub
End If

Dim cNomeArquivoGerado As String
cNomeArquivoGerado = GerarArquivoNFC(Combo1, mskDataInicial, mskDataFinal)
If cNomeArquivoGerado <> "" Then
   If MsgBox("Arquivo [" & cNomeArquivoGerado & "] gerado com sucesso. " & vbCrLf & vbCrLf & UCase("Deseja grava-lo em outro lugar ?"), vbQuestion + vbYesNo) = vbYes Then
      Dim cLocal As String
      cLocal = BuscaDiretorioCPU(Me.hWnd, "Arquivo NOTA FISCAL CIDADÃ")
      If Len(Trim(cLocal)) > 0 Then
        If Dir(cLocal, vbDirectory) <> "" Then
           If Copia_de_Arquivo(Replace(cLocal & "\" & Dir(cNomeArquivoGerado), "\\", "\"), cNomeArquivoGerado, Me.hWnd, True, False) Then
              MsgBox "Arquivo copiado com sucesso!!", vbInformation
           End If
        End If
      End If
   End If
Else
    MsgBox "Não possivel realizar a geração do arquivo", vbExclamation
End If

Exit Sub
skjdksj:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
    Unload Me
    End
End If


End Sub





Function GerarArquivoNFC(cModeloECF As String, dDataInicial As Date, dDataFinal As Date) As String
On Error GoTo kjdskjdk
Dim cNomeArquivo As String

If cModeloECF = "Bematech MP20 FII" Then
    cNomeArquivo = GerarArquivoNFC_Bematech(cModeloECF, dDataInicial, dDataFinal)
Else
    MsgBox "O arquivo para este Modelo de ecf (" & cModeloECF & ") está em fase de desenvolvimento. Aguarde Liberação de Versão compatível", vbExclamation
End If

GerarArquivoNFC = cNomeArquivo

Exit Function
kjdskjdk:
MsgBox Err.Description
End Function


Function GerarArquivoNFC_Bematech(cModeloECF As String, dDataInicial As Date, dDataFinal As Date) As String
On Error GoTo kjdskjdk
Dim nLinha As Double
Dim nArquivoNFC As Double
Dim cNomeArquivoNFC As String
Dim cNomeArquivo As String
Dim nLinhasArquivoNFC As Double
cNumeroDeSerie = Space(16)

Bematech_FI_NumeroSerie cNumeroDeSerie

cNomeArquivoNFC = Replace(CurDir & "\NFC_" & Trim(cNumeroDeSerie) & "_" & Format(dDataInicial, "ddmmyyyy") & "_" & Format(dDataFinal, "ddmmyyyy") & ".TXT", "\\", "\")


frmNotaFiscalCidadaGerarArquivo.cmdGerarArquivo.Caption = "Lendo MFD..."

Dim cNomeArquivoOrigem As String
Dim cNomeArquivoDestino As String
Dim cTipoSped As String
Dim cCFOP As String
Dim cCODLanc As String
Dim cPIS As String
Dim cConfins As String

cTipoSped = "T"
cCFOP = "5112"
cCODLanc = " "
cPIS = "00,00"
cConfins = "00,00"
cDataInicial = CStr(Format(dDataInicial, "dd/mm/yyyy"))
cDataFinal = CStr(Format(dDataFinal, "dd/mm/yyyy"))

cNomeArquivo = Replace(CurDir & "\espelhomfd_" & Trim(cNumeroDeSerie) & "_" & Format(dDataInicial, "ddmmyyyy") & "_" & Format(dDataFinal, "ddmmyyyy") & ".TXT", "\\", "\")

Bematech_FI_GeraRegistrosSpedMFD cNomeArquivoOrigem, cNomeArquivo, cDataInicial, cDataFinal, cTipoSped, cCFOP, cCODLanc, cPIS, cConfins

'cNomeArquivo = BuscaArquivo(Me, "*.*", CurDir, "Informe o arquivo da MFD", "*.*", False) '

frmNotaFiscalCidadaGerarArquivo.cmdGerarArquivo.Caption = "Gerar Arquivo"

If Dir(cNomeArquivo) = "" Or cNomeArquivo = "" Then
    MsgBox "Não foi informado o arquivo da mfd", vbExclamation
    Exit Function
End If

DoEvents




If Dir(cNomeArquivo) <> "" Then

    nLinha = ContarLinhas(cNomeArquivo)

    frmProgresso.Caption = "GERANDO ARQUIVO(S) NOTA FISCAL CIDADÃ"
    frmProgresso.pbProgresso.Min = 0
    frmProgresso.pbProgresso.Max = IIf(nLinha = 0, 1, nLinha)
    frmProgresso.Show

    nLinha = 1



    Dim FluxoDados As TextStream
    Dim cLinha As String
    Set FluxoDados = AbrirArquivo_FSO(cNomeArquivo)
    Dim vrDados As Variant
    Dim cCOO As String
    Dim cDataEmissao As String
    Dim nValorBC As Currency
    Dim cCPF As String
    Dim nValorICM As Currency
    
    Dim nTOTValorBC As Currency
    Dim nTOTValorICM As Currency
    Dim dData  As Date
    Dim nPercICM As Currency
    Dim nValorProduto As Currency
    Dim nValorDesconto As Currency
    Dim nValorNota As Currency
    Dim nLinhaRegistros20 As Double
    
    If Dir(cNomeArquivoNFC) <> "" Then
        Kill cNomeArquivoNFC
    End If
    
    nArquivoNFC = CriarArquivo(cNomeArquivoNFC)
    GravaLinhaNoArquivo nArquivoNFC, "10|1|1.00|" & DeixarSomenteNumero(Form1.lojaAtual.Recordset.Fields("cnpj").Value) & "|" & DeixarSomenteNumero(Form1.lojaAtual.Recordset.Fields("IE").Value) & "|" & Format(dDataInicial, "mmyyyy") & vbCrLf
    
    While Not FluxoDados.AtEndOfStream
          
          
          'frmProgresso.lblMSG.Text = frmProgresso.lblMSG.Text & "Gerando Arquivo Data : " & Format(dDataFinal, "mm/yyyy") & vbCrLf
          
          cLinha = FluxoDados.ReadLine
c460:
          If cLinha Like "|C460|*" Then
             If nValorNota = 0 Then
                vrDados = Split(cLinha, "|")
                If Trim(vrDados(3)) = "00" Then
                    cCOO = vrDados(4)
                    cDataEmissao = vrDados(5)
                    
                    dData = FormatarStringEmData(cDataEmissao, "dd/mm/yyyy", "/")
                    If dData < dDataInicial Or dData > dDataFinal Then
                        MsgBox "O arquivo de movimento [Linha : " & nLinha & "] possui data(s) fora do período informado", vbExclamation
                        cNomeArquivoNFC = ""
                        GoTo saida
                    End If
                    
                    cCPF = vrDados(9)
                    
                    If Not CPF_Validar(cCPF) Then
                        cCPF = ""
                    End If
                    
                    nValorNota = FormatarNumeroPadraoRegional_2(CStr(vrDados(6)))
                End If
             Else
             
                nLinhasArquivoNFC = nLinhasArquivoNFC + 1
                
                GravaLinhaNoArquivo nArquivoNFC, "20|2|1|0||" & cCOO & "|" & cDataEmissao & "|" & cDataEmissao & "|" & cCPF & "||" & nTOTValorBC & "|" & nTOTValorICM & "|" & nValorProduto & "|0|0|" & nValorNota & vbCrLf
             
                nTOTValorBC = 0
                nTOTValorICM = 0
                nValorNota = 0
                nValorProduto = 0
                GoTo c460
             End If
          ElseIf cLinha Like "|C470|*" Then
                vrDados = Split(cLinha, "|")
                nValorProduto = nValorProduto + FormatarNumeroPadraoRegional_2(CStr(vrDados(6)))
                nPercICM = FormatarNumeroPadraoRegional_2(CStr(vrDados(9)))
                nValorBC = FormatarNumeroPadraoRegional_2(CStr(vrDados(6)))
                nValorICM = Round2((nValorBC * nPercICM / 100), 2)
                nTOTValorBC = nTOTValorBC + nValorBC
                nTOTValorICM = nTOTValorICM + nValorICM
          End If
          
          
          
          If nLinha <= frmProgresso.pbProgresso.Max Then
            DoEvents
            frmProgresso.pbProgresso.Value = nLinha
          End If
          
          nLinha = nLinha + 1
          
    Wend
saida:
    GravaLinhaNoArquivo nArquivoNFC, "90|" & nLinhasArquivoNFC & "|" & nLinhasArquivoNFC + 2 & vbCrLf
    
    Unload frmProgresso
    
    FluxoDados.Close
    
    Close #nArquivoNFC
    
    GerarArquivoNFC_Bematech = cNomeArquivoNFC

Else
    MsgBox "Não foi possivel obter o arquivo de espelho da MFD", vbExclamation
End If
 


Exit Function
kjdskjdk:
MsgBox Err.Description
Resume Next
End Function

