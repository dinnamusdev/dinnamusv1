VERSION 5.00
Begin VB.Form Teste_consumo_MFD 
   Caption         =   "Teste_consumo_MFD"
   ClientHeight    =   8385
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   18270
   LinkTopic       =   "Form1"
   ScaleHeight     =   8385
   ScaleWidth      =   18270
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox check_log 
      Caption         =   "Reenviar Log"
      Height          =   375
      Left            =   8160
      TabIndex        =   32
      Top             =   5880
      Width           =   1815
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Limpar ListBox"
      Height          =   375
      Left            =   6600
      TabIndex        =   31
      Top             =   5880
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Sair"
      Height          =   375
      Left            =   16920
      TabIndex        =   30
      Top             =   7920
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Recalcular"
      Height          =   375
      Left            =   240
      TabIndex        =   29
      Top             =   7920
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Limpar Logs"
      Height          =   375
      Left            =   13680
      TabIndex        =   21
      Top             =   5880
      Width           =   1215
   End
   Begin VB.TextBox txt_logdesc 
      Height          =   4575
      Left            =   14400
      TabIndex        =   19
      Top             =   1200
      Width           =   2295
   End
   Begin VB.TextBox txt_logcodigo 
      Height          =   4575
      Left            =   11880
      TabIndex        =   18
      Top             =   1200
      Width           =   2175
   End
   Begin VB.TextBox txt_status 
      Height          =   4695
      Left            =   6600
      TabIndex        =   16
      Top             =   1080
      Width           =   4935
   End
   Begin VB.Frame Frame2 
      Caption         =   "Cupon Fiscal"
      Height          =   2415
      Left            =   120
      TabIndex        =   10
      Top             =   3360
      Width           =   6375
      Begin VB.CommandButton Command5 
         Caption         =   "Imprime Cupon(s)"
         Height          =   375
         Left            =   4560
         TabIndex        =   37
         Top             =   960
         Width           =   1695
      End
      Begin VB.CheckBox Check4 
         Caption         =   "Perguntar Status Cupom (Cupom)"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   1920
         Width           =   2775
      End
      Begin VB.CheckBox Check3 
         Caption         =   "Perguntar GT (Cupom)"
         Height          =   195
         Left            =   120
         TabIndex        =   35
         Top             =   1680
         Width           =   2295
      End
      Begin VB.CheckBox Check2 
         Caption         =   "Perguntar SubTotal (Item)"
         Height          =   255
         Left            =   120
         TabIndex        =   34
         Top             =   1320
         Width           =   2895
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Perguntar impressora ligada item"
         Height          =   375
         Left            =   120
         TabIndex        =   33
         Top             =   960
         Width           =   2895
      End
      Begin VB.TextBox txt_qtdcupons 
         Height          =   285
         Left            =   3600
         TabIndex        =   14
         Text            =   "1"
         Top             =   600
         Width           =   2655
      End
      Begin VB.TextBox txt_qtditens 
         Height          =   285
         Left            =   3600
         TabIndex        =   12
         Text            =   "10"
         Top             =   240
         Width           =   2655
      End
      Begin VB.Label Label7 
         Caption         =   "Quantos cupons você deseja:"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   3135
      End
      Begin VB.Label Label6 
         Caption         =   "Quantos itens você deseja em cada cupom:"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   3255
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Parametros para o Teste"
      Height          =   2415
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   6375
      Begin VB.TextBox txt_qtdcod 
         Height          =   375
         Left            =   3240
         TabIndex        =   9
         Text            =   "13"
         Top             =   1920
         Width           =   3015
      End
      Begin VB.TextBox txt_qtdletras 
         Height          =   375
         Left            =   3240
         TabIndex        =   7
         Text            =   "10"
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox txt_coditem 
         Height          =   285
         Left            =   3240
         TabIndex        =   5
         Text            =   "1234567890123"
         Top             =   840
         Width           =   3015
      End
      Begin VB.TextBox txt_letras 
         Height          =   375
         Left            =   3240
         TabIndex        =   3
         Text            =   "ABCDEFGHIJKLMNOPQRSTUVXZKWY"
         Top             =   240
         Width           =   3015
      End
      Begin VB.Label Label5 
         Caption         =   "Quantidade de digitos no codigo:"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   2040
         Width           =   2775
      End
      Begin VB.Label Label4 
         Caption         =   "Quantidade de Letras Aleatorias:"
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   1440
         Width           =   2775
      End
      Begin VB.Label Label3 
         Caption         =   "Código do item Aleatorio:"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   840
         Width           =   2775
      End
      Begin VB.Label Label2 
         Caption         =   "Letras aleatorias para a descrição do Item:"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   3135
      End
   End
   Begin VB.Label Label17 
      Caption         =   "Bytes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4800
      TabIndex        =   28
      Top             =   7320
      Width           =   1815
   End
   Begin VB.Label Label16 
      Caption         =   "000000000"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2520
      TabIndex        =   27
      Top             =   7320
      Width           =   2055
   End
   Begin VB.Label Label15 
      Caption         =   "MFD em Bytes:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   26
      Top             =   7320
      Width           =   2055
   End
   Begin VB.Label Label14 
      Caption         =   "Minimo"
      Height          =   375
      Left            =   240
      TabIndex        =   25
      Top             =   6840
      Width           =   1335
   End
   Begin VB.Label Label13 
      Caption         =   "Disponivel"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4200
      TabIndex        =   24
      Top             =   6360
      Width           =   2175
   End
   Begin VB.Label Label12 
      Caption         =   "00,00"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2640
      TabIndex        =   23
      Top             =   6360
      Width           =   1695
   End
   Begin VB.Label Label11 
      Caption         =   "MFD em %:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   22
      Top             =   6360
      Width           =   2055
   End
   Begin VB.Label Label10 
      Caption         =   "Log Descrição:"
      Height          =   375
      Left            =   14400
      TabIndex        =   20
      Top             =   840
      Width           =   1815
   End
   Begin VB.Label Label9 
      Caption         =   "Log Código:"
      Height          =   255
      Left            =   11880
      TabIndex        =   17
      Top             =   840
      Width           =   1815
   End
   Begin VB.Label Label8 
      Caption         =   "Status Envio:"
      Height          =   255
      Left            =   6600
      TabIndex        =   15
      Top             =   720
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "TESTE DE CONSUMO DE MFD"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5175
   End
End
Attribute VB_Name = "Teste_consumo_MFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
txt_logcodigo.Text = " "
txt_logdesc.Text = " "
End Sub

Private Sub Command3_Click()
Unload Me
End Sub

Private Sub Command4_Click()
txt_status.Text = " "

End Sub

Private Sub Command5_Click()
Dim Int_Qtd_Cupom As Integer 'Guarda a Quantidade de Cupom desejado
Dim Int_Qtd_Itens As Integer 'Guarda a Quantidade de Item desejado
Dim Str_Qtd_Cupom As String  'Recebe do InputBox a Qtd desejada
Dim Str_Qtd_Itens As String  'Recebe do InputBox a Qtd desejada
Dim Str_TimeInicial As String 'Recebe o time Inicial
Dim Str_TimeFinal As String 'Recebe o time Final
Dim Str_DescricaoRamdom As String 'recebe a string da descricao ramdomica
Dim Str_CodigoRamdom As String 'recebe a string do codigo ramdomico
Dim Str_NumeroLinhas As String
Dim Int_ContaRamdom As Integer 'contador para gerar randomico
Dim Int_Tamanho As Integer
Dim Str_GT As String 'recebe o Grande Total
Dim Str_SubTotal As String 'recebe o SubTotal
Dim Str_StatusCupom As String 'recebe o Status do Cupom Fiscal (1)Aberto e (0)Fechado
Dim Int_ImpressoraLigada As Integer 'recebe o Status de ECF (1)Ligado (0)Desligado
Dim Int_RetornoFuncao As Integer
'begin
 ' Str_Qtd_Cupom = txt_qtdcupons.Text
 ' Str_Qtd_Itens = txt_qtditens.Text
 ' Str_NumeroLinhas = "1"
 ' Int_Qtd_Cupom = CInt(Str_Qtd_Cupom)

 ' If (Str_Qtd_Cupom = "" And Str_Qtd_Itens = "" And Str_NumeroLinhas = "1") Then
    
   ' Str_TimeInicial = CDate(Time)

  'LB_StatusEnvio.Items.Add ("TIME INICIAL = " + Str_TimeInicial)
 ' LB_StatusEnvio.Refresh

 ' While (Int_Qtd_Cupom <> 0)
   
     ' Str_StatusCupom = Space(1)
      
     ' iRetorno = rRetornarInformacao_ECF_Daruma("56", Str_StatusCupom)
      ' If CInt(Str_StatusCupom) = 1 Then
        'Int_Retorno = iCFCancelar_ECF_Daruma()

     ' If CInt(Str_StatusCupom) = 0 Then
        
        '  Int_ContaRamdom = 0
        '  If (PerguntarLigada.Checked = True) Then
          
            '  Int_ImpressoraLigada = rVerificarImpressoraLigada_ECF_Daruma()
            '  If (Int_ImpressoraLigada <> 1) Then
              '  MsgBox ("ECF Desligado! Daruma Framework")
                
                
         ' End If
          
         ' If (PerguntarGT.Checked = True) Then
          
          '    Str_GT = Space(20)
          '    iRetorno = rRetornarInformacao_ECF_Daruma("1", Str_GT)
          ''    If (Int_RetornoFuncao <> 1) Then
         '       MsgBox ("Erro na Execucao da Funcao Grande Total!  Daruma Framework")

        '  End If
          
         '  iRetorno = iCFAbrirPadrao_ECF_Daruma()
           
        '  If (PerguntarStatusCupom.Checked = True) Then
         
            '  Str_StatusCupom = Space(2)
              
            '  iRetorno = rRetornarInformacao_ECF_Daruma("56", Str_StatusCupom)
             ' If (Int_RetornoFuncao <> 1) Then
              '  MsgBox ("Erro na Execucao da Funcao Status Cupom Fiscal!  Daruma Framework")

         ' End If
          
  '      Loop
        

     ' Int_Qtd_Itens = CInt(Str_Qtd_Itens)
     ' While (Int_Qtd_Itens <> 0)
      
       ' begin
        ' If (StrToInt(Str_NumeroLinhas) = 1) Then
            
            ' If CH_ReenviarLog.Checked = True Then
                
                ' Int_ContaRamdom = 0
                  'While (Int_ContaRamdom <> LB_LogCodigo.Count)
                  
                  
                             ' If (PerguntarLigada.Checked = True) Then
                              
                                  'Int_ImpressoraLigada = rVerificarImpressoraLigada_ECF_Daruma()
                                 ' If (Int_ImpressoraLigada <> 1) Then
                                   ' MsgBox ("ECF Desligado! Vamos Cancelar o Cupom  Daruma Framework")
                                    
                              ' End If
                               
                 '     Int_Retorno = iCFVenderResumido_ECF_Daruma("II", "0,100", LB_LogCodigo.Items.Strings[Int_ContaRamdom], LB_LogDescricao.Items.Strings[Int_ContaRamdom])
                      
                     ' Int_ContaRamdom = (Int_ContaRamdom + 1)
                      ' If (PerguntarSubTotal.Checked = True) Then
                        
                         ' Str_SubTotal = Space(20)
                         ' Int_RetornoFuncao = rCFSubTotal_ECF_Daruma(Str_SubTotal)
                         ' If (Int_RetornoFuncao <> 1) Then
                          
                           ' MsgBox ("Erro na Execucao da Funcao SubTotal!  Daruma Framework")
                           ' End If
                            
                   ' End If
                    

                '  Int_Qtd_Itens = 1
                '  Int_Qtd_Cupom = 1
             '  End If
               

             ' If ((true) And
                 ' (CH_ReenviarLog.Checked <> true)) Then
              '  begin
                '  // Primeiro vamos gerar o codigo randomico
                '  Int_ContaRamdom := StrToInt(TX_QtdDigitoAleatorio.Text);
                  'Str_CodigoRamdom := '';
                 ' While (Int_ContaRamdom <> 0) do
                   ' begin
                      'Str_CodigoRamdom := Str_CodigoRamdom +
                                       '   IntToStr(Trunc(Length(TX_CodigoAleatorio.Text) * Random));
                      'Int_ContaRamdom := (Int_ContaRamdom - 1);
                    'end;

                  '// Pegar a Descricao Aleatoria
                  'Int_ContaRamdom := StrToInt(TX_QtdLetraAleatoria.Text);
                  'Str_DescricaoRamdom := '';
                 ' While (Int_ContaRamdom <> 0) do
                   ' begin
                     ' Int_Tamanho:=0;
                      'Int_Tamanho:= Length(TX_DescricaoAleatoria.Text);
                      'Int_Tamanho:= Trunc((Int_Tamanho * Random) + 1);
                      'Str_DescricaoRamdom := Str_DescricaoRamdom + copy(TX_DescricaoAleatoria.Text, Int_Tamanho, 1);
                      'Int_ContaRamdom := (Int_ContaRamdom - 1);
                    'end;
                    'If (PerguntarLigada.Checked = True) Then
                   ' begin
                      'Int_ImpressoraLigada := rVerificarImpressoraLigada_ECF_Daruma();
                      'If (Int_ImpressoraLigada <> 1) Then
                         ' Application.MessageBox('ECF Desligado!','Daruma Framework');
                     ' end;
                 ' Int_Retorno := iCFVenderResumido_ECF_Daruma(pchar('II'), pchar('0,10'), Str_CodigoRamdom,Str_DescricaoRamdom);
                 ' LB_LogCodigo.Items.Add(Str_CodigoRamdom);
                 ' LB_LogDescricao.Items.Add(Str_DescricaoRamdom);
                 ' If (PerguntarSubTotal.Checked = True) Then
                       '   SetLength(Str_SubTotal,20);
                         ' Int_RetornoFuncao := rCFSubtotal_ECF_Daruma(Str_Subtotal);
                         ' If (Int_RetornoFuncao <> 1) Then
                          ' Application.MessageBox('Erro na Execucao da Funcao SubTotal!','Daruma Framework');
                        'end;
                'end; //If (CH_CapacidadeMFD.Value = 1 And CH_ReenviarLog.Value <> 1) Then

             ' If (False) Then
               'begin
                   ' If (PerguntarLigada.Checked = True) Then
                    'begin
                     'Int_ImpressoraLigada := rVerificarImpressoraLigada_ECF_Daruma();
                     ' If (Int_ImpressoraLigada <> 1) Then
                         ' Application.MessageBox('ECF Desligado!','Daruma Framework');
                     ' //LB_StatusEnvio.Items.Add('VerificaImpressoraLigada = ' + IntToStr(Int_ImpressoraLigada));
                     ' //LB_StatusEnvio.Refresh;
                    'end;
                     ' Int_Retorno := iCFVenderResumido_ECF_Daruma(pchar('II'), pchar('0,10'), pchar('1234567890123'), pchar('teste de vende item'));
               ' end;

              'LB_StatusEnvio.Items.Add('Retorno do comando = ' + IntToStr(Int_Retorno));
             ' LB_StatusEnvio.Refresh;
              'If (PerguntarSubTotal.Checked = True) Then
                      '  begin
                         ' SetLength(Str_SubTotal,20);
                         ' Int_RetornoFuncao := rCFSubtotal_ECF_Daruma(Str_Subtotal);
                         'If (Int_RetornoFuncao <> 1) Then
                          'Application.MessageBox('Erro na Execucao da Funcao SubTotal!','Daruma Framework');
                       ' end;
           ' End
         ' Else
           'begin
                   ' If (PerguntarLigada.Checked = True) Then
                    'begin
                      'Int_ImpressoraLigada := rVerificarImpressoraLigada_ECF_Daruma();
                      'If (Int_ImpressoraLigada <> 1) Then
                      '    Application.MessageBox('ECF Desligado!','Daruma Framework');
                   ' end;
                     ' Int_Retorno := iCFVenderResumido_ECF_Daruma(pchar('II'), pchar('1,00'), pchar('1234567890123'), pchar('Minha Caneta, Mi Bolígrafo'));
                      '  If (PerguntarSubTotal.Checked = True) Then
                       ' begin
                          'SetLength(Str_SubTotal,20);
                         ' Int_RetornoFuncao := rCFSubtotal_ECF_Daruma(Str_Subtotal);
                         ' If (Int_RetornoFuncao <> 1) Then
                         ' Application.MessageBox('Erro na Execucao da Funcao SubTotal','Daruma Framework');
                       ' end;
            'end;

         ' If (Int_Retorno <> 1) Then
           ' begin
             ' Application.MessageBox('Foi Detectado Erro na Venda de Item!! Vamos Cancelar o Cupom','Daruma Framework');
              'Int_Retorno:= iCFCancelar_ECF_Daruma();
            'end;

         ' Int_Qtd_Itens := (Int_Qtd_Itens - 1);
       ' end; //While do Item
     ' If (PerguntarLigada.Checked = True) Then
     ' begin
        ' Int_ImpressoraLigada := rVerificarImpressoraLigada_ECF_Daruma();
         ' If (Int_ImpressoraLigada <> 1) Then
           ' Application.MessageBox('ECF Desligado! Vamos Cancelar o Cupom','Daruma Framework');
     ' end;
      'If (PerguntarSubTotal.Checked = True) Then
                        'begin
                         ' SetLength(Str_SubTotal,20);
                         ' Int_RetornoFuncao := rCFSubtotal_ECF_Daruma(Str_Subtotal);
                          'If (Int_RetornoFuncao <> 1) Then
                            'Application.MessageBox('Erro na Execucao da Funcao SubTotal','Daruma Framework');
                        'end;
       ' Int_Retorno:= iCFTotalizarCupomPadrao_ECF_Daruma();
       ' Int_Retorno:= iCFEfetuarPagamentoPadrao_ECF_Daruma();
        'Int_Retorno:= iCFEncerrarPadrao_ECF_Daruma();
      'Int_ContaRamdom := 0;
     ' Int_Qtd_Cupom := (Int_Qtd_Cupom - 1);
     ' If (PerguntarGT.Checked = True) Then
        '  begin
          '    SetLength(Str_GT,20);
            '  Int_RetornoFuncao :=  rRetornarInformacao_ECF_Daruma('1',Str_GT);
            '' If (Int_RetornoFuncao <> 1) Then
               ' Application.MessageBox('Erro na Execucao da Funcao SubTotal','Daruma Framework');
         ' end;
   ' Loop 'While do Cupom

 ' Str_TimeFinal := TimeToStr(Time);
 ' LB_StatusEnvio.Items.Add('TIME FINAL = ' + Str_TimeFinal);
 ' LB_StatusEnvio.Items.Add('  ');
 'LB_StatusEnvio.Items.Add('  ');
  'ShowMessage('TimeInicial = ' + Str_TimeInicial + (#13) + (#10) + 'TimeFinal = ' + Str_TimeFinal);

  'LB_StatusEnvio.Refresh;
  'FR_MenuImpressoraFiscal_Principal.DarumaFramework_Mostrar_Retorno(Int_Retorno);


'end;
End Sub
