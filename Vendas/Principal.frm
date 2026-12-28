VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
Begin VB.Form Form1 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "DinnamuS - Vendas"
   ClientHeight    =   540
   ClientLeft      =   2040
   ClientTop       =   885
   ClientWidth     =   11595
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   DrawWidth       =   100
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Principal.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Palette         =   "Principal.frx":1E5A
   ScaleHeight     =   540
   ScaleWidth      =   11595
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin DevPowerFlatBttn.FlatBttn fltSair 
      Height          =   270
      Left            =   10875
      TabIndex        =   7
      Top             =   0
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   476
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "Fechar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      TextColor       =   14737632
      Object.ToolTipText     =   ""
   End
   Begin MSAdodcLib.Adodc abrirCX 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from abrirCaixa where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc AUDITORIA 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from AUDITORIA WHERE CODIGO=NULL"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox EoPai 
      Height          =   285
      Left            =   4440
      TabIndex        =   1
      Top             =   510
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSAdodcLib.Adodc Permissoes 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from permissoes where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   4200
      Top             =   510
   End
   Begin MSAdodcLib.Adodc lojaAtual 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox FAZ 
      Height          =   285
      Left            =   4440
      TabIndex        =   0
      Top             =   510
      Visible         =   0   'False
      Width           =   465
   End
   Begin VB.Label lbNomeLoja 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9480
      TabIndex        =   6
      Top             =   330
      Width           =   2175
   End
   Begin VB.Label lbNomeUsuario 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6360
      TabIndex        =   4
      Top             =   330
      Width           =   2100
   End
   Begin VB.Label lbLoja 
      BackStyle       =   0  'Transparent
      Caption         =   "Loja Atual:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8475
      TabIndex        =   5
      Top             =   330
      Width           =   885
   End
   Begin VB.Label lbUsuario 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuário:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5640
      TabIndex        =   3
      Top             =   330
      Width           =   735
   End
   Begin VB.Label texto 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0055D7F7&
      Height          =   270
      Left            =   8760
      TabIndex        =   2
      Top             =   80
      Visible         =   0   'False
      Width           =   2850
   End
   Begin VB.Image Barra_Logo 
      Height          =   525
      Left            =   0
      MouseIcon       =   "Principal.frx":68F0
      MousePointer    =   99  'Custom
      Picture         =   "Principal.frx":85EA
      ToolTipText     =   "Sobre o DinnamuS (Duplo Click)"
      Top             =   0
      Width           =   4350
   End
   Begin VB.Image Barra_Topo 
      Height          =   525
      Left            =   4320
      Picture         =   "Principal.frx":8BD6
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7380
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public vFormulario As String
Public mensagem_usuario As String
Public aberto As Boolean
Public Sub Ajusta_Tela()
    Me.Top = 0
    Me.Left = 0
    Me.Width = Screen.Width
    Barra_Topo.Left = Barra_Logo.Width
    Barra_Topo.Width = Me.Width - Barra_Logo.Width
    fltSair.Left = Me.Width - fltSair.Width - 10
    texto.Left = Me.Width - texto.Width - 200
    lbNomeLoja.Left = Me.Width - lbNomeLoja.Width - 200
    lbLoja.Left = lbNomeLoja.Left - lbLoja.Width
    lbNomeUsuario.Left = lbLoja.Left - lbNomeUsuario.Width
    lbUsuario.Left = lbNomeUsuario.Left - lbUsuario.Width
End Sub

Public Sub Sub_Main()
On Error GoTo ErroGeral
     
    If Command <> "" Then
        Dim vArr As Variant

        vArr = Split(Command, "|#|", 16)
        If IsNull(vArr(14)) = False Then
            ControleTEF = vArr(0)
            EoPai = vArr(1)
            cCodCaixa = CStr(vArr(2))
            cPorta = vArr(3)
            vECF = vArr(4)
            nLetra = vArr(5)
            CodUsuario = vArr(6)
            nCodUsuarioLogado = vArr(6)
            CodOperadorCaixa = vArr(7)
            vPrimeiraCarga = vArr(8)
            vNomeUsuario = vArr(9)
            vNomeUsuarioCaixa = vArr(10)
            vNomeLoja = vArr(11)
            vCodigoLoja = vArr(12)
            vTipoUsuario = vArr(13)
            Form1.vFormulario = vArr(14)
            CodVendaCaixa = vArr(15)
 
            If Len(Trim(Form1.vFormulario)) <= 0 Then
                MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
                End
            End If
            
            If vTipoUsuario = "Gerente" Or vTipoUsuario = "Caixa" Or vTipoUsuario = "Caixa_Liberado" Then
                UsuarioCaixa = True
                CodUsuarioCaixa = Val(CodOperadorCaixa)
                CodUsuarioCaixaVenda = Val(CodVendaCaixa)
            End If
            If vFormulario = "Venda" Or vFormulario = "Orçamento" Then
                If Len(Trim(cCodCaixa)) <= 0 Or Len(Trim(CodUsuario)) <= 0 Or Len(Trim(CodOperadorCaixa)) <= 0 Then
                    MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
                    End
                End If
            End If
        Else
            MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
            End
        End If
    Else
        MsgBox "Este módulo não pode ser aberto separadamente.", vbCritical, "DinnamuS - Vendas"
        End
    End If

Exit Sub
ErroGeral:
MsgBox "Erro ao executar o módulo de estoque:" & Err.Description, vbCritical, "DinnamuS - Automação"
Resume Next
End Sub

Private Sub fltSair_Click()
    End
End Sub

Private Sub Form_Activate()
On Error GoTo skdfkj
      
    Ajusta_Tela
    lbNomeUsuario.Caption = vNomeUsuario
    lbNomeLoja.Caption = vNomeLoja
    
    
    
    Form1.lojaAtual.RecordSource = "select * from lojas where codigo=" & vCodigoLoja
    Form1.lojaAtual.Refresh

    If Len(Trim(vFormulario)) > 0 And aberto = False Then
        aberto = True
             
        If vFormulario = "Orçamento" Then
'            MsgBox "Teste 1"
            Orcamento.tipodocumento = "Orçamento"

            Orcamento.Show 1
                 
            End
        ElseIf vFormulario = "Orc_OutrasOp" Then
            Orcamento.tipodocumento = "Orçamento"
            Orcamento.bVendaOutrasOperacoes = True
            Orcamento.Show 1
            End
        ElseIf vFormulario = "Venda" Then
            Orcamento.tipodocumento = "Venda"
             Orcamento.Show 1
            End
        ElseIf vFormulario = "Cotação" Then
            Orcamento.tipodocumento = "Cotação"
            Orcamento.Show 1
            If vTipoUsuario = "vendedor" Then
                Dim ValRet
                Dim vStr As String
                vStr = CurDir & "\Dinnamus.exe "
                ValRet = Shell(vStr & " Carregando_pela_segunda_vez", vbNormalFocus)
                End
            End If
            End
        ElseIf vFormulario = "frmNotasEmEdicao" Then
            frmNotasEmEdicao.Show 1
            End
            
        ElseIf vFormulario = "frmNovaUnificacao" Then
            frmNovaUnificacao.Show 1
            End
        ElseIf vFormulario = "Unificado" Then
            unificacao.Show 1
            End
        ElseIf vFormulario = "frmRevenda" Then
            
            frmRevenda.Show 1
            End
        ElseIf vFormulario = "frmPublicidade" Then
            
            frmPublicidade.Show 1
            End
        ElseIf vFormulario = "frmPDVGerenciar" Then
            frmPDVGerenciar.Show 1
            End
        ElseIf vFormulario = "Resumo_Caixa" Then
            ConsultaCaixa.Show 1
            End
        ElseIf vFormulario = "Controle_Caixa" Then
            caixa.Show 1
            End
       ElseIf vFormulario = "BalanceteCaixa" Then
            BalanceteCaixa.Show 1
            End
        ElseIf vFormulario = "TrocarOperadorCaixa" Then
            TrocarOperadorCaixa.Show 1
            End
       ElseIf vFormulario = "frmGerenciarEncomendas" Then
            
            frmGerenciarEncomendas.Show 1
            End
            
       ElseIf vFormulario = "frmNotaFiscalCidadaGerarArquivo" Then
            
            frmNotaFiscalCidadaGerarArquivo.Show
        
      ElseIf vFormulario = "BAIXARXML" Then
            
            NFE_BaixarXML
            End
        
            
            
        ElseIf vFormulario = "frmConsultaGeralTempoReal" Then
            

            End
            
             
            
        ElseIf vFormulario = "frmNotaFiscal" Then
            
            frmNotaFiscal.Show 1
            End
            
        ElseIf vFormulario = "frmGerarArquvosCargarNFE" Then
               frmGerarArquvosCargarNFE.Show
               
        ElseIf vFormulario = "frmNotaFiscalEletronica" Then
            
            frmNotaFiscalEletronica.Show
            
        ElseIf vFormulario = "frmFaturarNotas" Then
            frmFaturarNotas.Show 1
            End
        ElseIf vFormulario = "frmFaturarNotas" Then
            frmFaturarNotas.Show 1
            End
        ElseIf vFormulario = "StatusECF" Then
            StatusEcf
            End
        ElseIf vFormulario = "DebitoCliente" Then
            DebitoCliente.Show 1
            End
        ElseIf vFormulario = "ImpRelOrc" Then
            ImpRelOrc.Show 1
            End
        ElseIf vFormulario = "frmComissaoPorFaixa" Then
            frmComissaoPorFaixa.Show 1
            End
        ElseIf vFormulario = "frmBI" Then
            frmBI.Show
            
            
        ElseIf vFormulario = "CotCanceladas" Then
        
            CotCanceladas.Show 1
            End
            
        ElseIf vFormulario = "frmResumoCotacao" Then
            frmResumoCotacao.Show 1
            End
        ElseIf vFormulario = "SincronizarCartaoFidelidade" Then
        
            SincronizarCartaoFidelidade.Show 1
            End
        ElseIf vFormulario = "SincronizarCartaoFidelidadeMatriz" Then
        
            SincronizarCartaoFidelidadeMatriz.Show 1
            End
        ElseIf vFormulario = "ManutencaoComissaoVendedor" Then
            ManutencaoComissaoVendedor.Show 1
            End
         ElseIf vFormulario = "dlLeMF" Then
            dlLeMF.Show 1
            End
        ElseIf vFormulario = "TabelaDeGrupoDeServicos" Then
            TabelaDeGrupoDeServicos.Show 1
            End
        ElseIf vFormulario = "ComissaoDeGrupoProdutos" Then
            ComissaoDeGrupoProdutos.Show 1
            End
        ElseIf vFormulario = "AtendimentoServicos" Then
            AtendimentoServicos.Show 1
            End
        ElseIf vFormulario = "RelatorioComissaoOS" Then
            RelatorioComissaoOS.Show 1
            End
        ElseIf vFormulario = "CadItemServ" Then
            CadItemServ.Show 1
            End
        ElseIf vFormulario = "frmEntregaVenda" Then
            frmEntregaVenda.Show 1
            End
        ElseIf vFormulario = "frmAgenda" Then
            frmAgenda.Show 1
            End
        ElseIf vFormulario = "ConsultarEstoque" Then
            ConsultarEstoque.Show
            
        ElseIf vFormulario = "ConsultaGeralCaixa" Then
            ConsultaGeralCaixa.Show 1
            End
        ElseIf vFormulario = "abrircaixa" Then
            abrircaixa.Show 1
            End
        ElseIf vFormulario = "CancelaCupomFiscal" Then
            CancelaCupomFiscal
            End
        ElseIf vFormulario = "LeituraX" Then
            LeituraX
            End
        ElseIf vFormulario = "reducaoZ" Then
            reducaoZ
            End
        ElseIf vFormulario = "EncerraCaixa" Then
            EncerraCaixa
            End
        ElseIf vFormulario = "PagarDoc" Then
            PagarDoc.Show 1
            End
        ElseIf vFormulario = "FrmServicos" Then
            frmServicos.Show 1
            End
        ElseIf vFormulario = "frmConsultaEstoque" Then
            
            frmConsultaEstoque.Show 1
            End
        ElseIf vFormulario = "frmNFERegistro" Then
            
            frmNFEREgistro.Show 1
            End
            
        ElseIf vFormulario = "frmCatalogo" Then
            
            frmCatalogo.Show 1
            End
            
        ElseIf vFormulario = "CadRespServ" Then
            CadRespServ.Show 1
            End
        ElseIf vFormulario = "frmRelEntrega" Then
            frmRelEntrega.Show 1
            End
        Else
            MsgBox "Objeto não encontrado.", vbInformation, "DinnamuS"
            End
        End If
    End If
Exit Sub
skdfkj:

MsgBox Err.Description
Resume Next

End Sub

Private Sub Form_Load()
On Error GoTo sjksdjk
 
    Sub_Main
    aberto = False
Exit Sub
sjksdjk:
MsgBox Err.Descriptiond
Resume Next
End Sub

Private Sub Form_Terminate()
End
End Sub

Private Sub Form_Resize()
    Ajusta_Tela
End Sub

Function VerPermissao(nIndice As Integer) As Integer
           cUsuario = CodUsuario
           Permissoes.Recordset.MoveFirst
           Permissoes.Recordset.Find ("codusuario='" & cUsuario & "' and codmodulo='" & nIndice & "'")
           If Not Permissoes.Recordset.EOF Then
              VerPermissao = 1
           Else
              MsgBox "Usuário não tem permissão de acesso a este modulo", vbInformation
              VerPermissao = 0
           End If
End Function

Public Sub CancelaCupomFiscal()
On Error GoTo asksadjkas

Me.Caption = "Cancelamento de Cupom Fiscal"
'Me.Refresh

If MsgBox("Confirma o Cancelamento do ultimo cupom fiscal?", vbYesNo, "Cupom Fiscal") = vbYes Then
  If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
     nRet = Bematech_FI_CancelaCupom()
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
     
  ElseIf vECF = "Corisco" Then
          Dim T As String
          Dim status As String
          T = ""
          status = CTV3.CancelarCupom("0", T)
  
  ElseIf vECF = "Daruma" Then
        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_CancelaCupom
        nRet3 = Daruma_FI_FechaPortaSerial
  ElseIf vECF = "Elgin X5,600,FIT" Then
        nRet1 = Elgin_AbrePortaSerial
        nRet2 = Elgin_CancelaCupom
        nRet3 = Elgin_FechaPortaSerial
        
  ElseIf vECF = "Daruma Framework" Then
        iCFCancelar_ECF_Daruma
        
  ElseIf vECF = "SWEDA MFD STxxxx" Then
        nRet1 = ECF_AbrePortaSerial
        nRet2 = ECF_CancelaCupom
        nRet3 = ECF_FechaPortaSerial
          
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
Public Sub StatusEcf()
On Error GoTo asksadjkas
  Dim clMensagens As New Collection
  Dim cMensagens As String
  If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
     
  ElseIf vECF = "Corisco" Then
  
  ElseIf vECF = "Daruma Framework" Then
        frmStatusECF.bManterFormAberto = True
        frmStatusECF.lblDadosECF = vECF
        frmStatusECF.Show 1
        Unload frmStatusECF
  ElseIf vECF = "SWEDA MFD STxxxx" Then
        nRet1 = ECF_AbrePortaSerial
        Set clMensagens = SWEDA_Mensagens()
        If clMensagens.Count > 0 Then
            For i = 1 To clMensagens.Count
                cMensagens = cMensagens & clMensagens(i) & vbCrLf
            Next
            MsgBox cMensagens, vbInformation, "Informações sobre o ECF " & vECF
            
            nRet3 = ECF_FechaPortaSerial
        End If
 ElseIf vECF = "Elgin X5,600,FIT" Then
        nRet1 = Elgin_AbrePortaSerial
        Set clMensagens = Elgin_Status_ECF()
        If clMensagens.Count > 0 Then
            
            For i = 1 To clMensagens.Count
                cMensagens = cMensagens & clMensagens(i) & vbCrLf
            Next
            MsgBox cMensagens, vbInformation, "Informações sobre o ECF - Elgin " & vECF
            
            nRet3 = Elgin_FechaPortaSerial
        End If
  ElseIf vECF = "NCR" Then
        
  End If

Exit Sub
asksadjkas:
MsgBox Err.Description
Resume Next
End Sub


Public Sub LeituraX()
On Error GoTo asksadjkas

Me.Caption = "Leitura X"
'Me.Refresh

If MsgBox("Confirma a Emissão da LEITURA X ?", vbYesNo, "Leitura X") = vbYes Then
    If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        nRet = Bematech_FI_LeituraX()
        'Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    
    ElseIf vECF = "Corisco" Then
        Dim cLeituraX As String
        Dim cMens As String

        status = CTV3.LeituraX("0", cLeituraX, cMens)
        MsgBox cLeituraX
          
    ElseIf vECF = "NCR" Then
        
        nRet = NCR_AbrePortaSerial()
        djkas = NCR_LeituraX()

    ElseIf vECF = "Daruma" Then
        
        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_LeituraX
        nRet3 = Daruma_FI_FechaPortaSerial
    ElseIf vECF = "Daruma Framework" Then
        
        
        nRet2 = iLeituraX_ECF_Daruma
        
        
    ElseIf vECF = "Elgin X5,600,FIT" Then
        
        nRet1 = Elgin_AbrePortaSerial
        nRet2 = Elgin_LeituraX
        nRet3 = Elgin_FechaPortaSerial
        
    ElseIf vECF = "SWEDA MFD STxxxx" Then
        
        nRet1 = ECF_AbrePortaSerial
        If MsgBox("É a primeira abertura do Dia?", vbYesNo + vbQuestion) = vbYes Then
           ECF_AberturaDoDia "", ""
        Else
           ECF_LeituraX
        End If
        
        nRet3 = ECF_FechaPortaSerial
    
    End If
End If
Exit Sub
asksadjkas:
MsgBox Err.Description
Resume Next
End Sub

Public Sub reducaoZ()
On Error GoTo sdsdajsdhasj

Me.Caption = "Redução Z"
'Me.Refresh

If MsgBox("Confirma a Emissão da REDUÇÃO Z ?", vbYesNo, "Redução Z") = vbYes Then
    If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        nRet = Bematech_FI_ReducaoZ("", "")
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
   
    ElseIf vECF = "Corisco" Then
        Dim cREducaoZ As String
        Dim cMens  As String
        status = CTV3.FecharECF("1", cREducaoZ, cMens)
        MsgBox cREducaoZ
    
    ElseIf vECF = "NCR" Then
        dDataInicial = InputBox("Data Inicial", "Redução Z")
        dDataFinal = InputBox("Data Final", "Redução Z")
        If Not IsDate(dDataFinal) Or Not IsDate(dDataInicial) Then Exit Sub
        
        nRet = NCR_AbrePortaSerial()
        
        ret = NCR_ReducaoZ(date, date)
    
    ElseIf vECF = "Daruma" Then
        MsgBox "Modelo ECF : " & vECF
        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_ReducaoZ(Format(date, "ddmmyy"), Format(Time, "hhmmss"))
        nRet3 = Daruma_FI_FechaPortaSerial
        MsgBox "Retorno do Metodo Redução Z : " & nRet2
        
    ElseIf vECF = "Daruma Framework" Then
        
        
        nRet2 = iReducaoZ_ECF_Daruma("", "")

                
        
    ElseIf vECF = "Elgin X5,600,FIT" Then

        nRet1 = Elgin_AbrePortaSerial
        nRet2 = Elgin_ReducaoZ(Format(date, "ddmmyy"), Format(Time, "hhmmss"))
        nRet3 = Elgin_FechaPortaSerial
        

    ElseIf vECF = "SWEDA MFD STxxxx" Then

        nRet1 = ECF_AbrePortaSerial
        nRet2 = ECF_FechamentoDoDia
        nRet3 = ECF_FechaPortaSerial

    End If
End If
Exit Sub
sdsdajsdhasj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub EncerraCaixa()
On Error GoTo Erro

Me.Caption = "Encerramento de Caixa"
'Me.Refresh

If MsgBox("Deseja encerra as atividades da impressora Fiscal no dia " & date, vbYesNo, "Encerramento da Atividades ECF") = vbYes Then
   If vECF = "NCR" Then
      If Not NCR_FimDia() Then MsgBox "Não foi possivel encerrar o dia FISCAL. Tente novamente", vbExclamation, "Encerramento do Dia Fiscal"
   End If
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub lerAliquotas()
On Error GoTo Erro

Me.Caption = "Leitura deAliquotas ECF"
'Me.Refresh

Dim cAliquotas As String
cAliquotas = Space(79)
If MsgBox("Confirma a leitura das Aliquotas da ECF", vbYesNo, "DinnamuS") = vbYes Then
   nRetorno = Bematech_FI_RetornoAliquotas(cAliquotas)
   MsgBox "Aliquotas Lidas do ECF " & cAliqoutas
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Carrega_Informacoes_ECF(vCodUsuarioCaixa As Integer)
On Error GoTo Erro

    If vCodUsuarioCaixa <> 0 Then
        With Form1.abrirCX
            .RecordSource = "select * from caixas where loja=" & Form1.lojaAtual.Recordset!Codigo & " AND Status='A' AND OperadorCX=" & vCodUsuarioCaixa
            .Refresh
            If .Recordset.RecordCount > 0 Then
                vECF = IIf(IsNull(.Recordset!impressorafiscal), "", Trim(.Recordset!impressorafiscal))
                cPorta = IIf(IsNull(.Recordset!Porta), "", Trim(.Recordset!Porta))
                ControleTEF = IIf(IsNull(.Recordset!AbilitarTEF) Or .Recordset!AbilitarTEF = 0, "", "S")
            Else
                vECF = ""
                cPorta = ""
                ControleTEF = ""
            End If
        End With
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Function ValidarNomeProduto(nome As String, IGChaveUnica As Double) As Boolean
On Error GoTo Erro

Dim cNomeProduto As String
Dim rst As New ADODB.Recordset
Set rst = Orcamento.dDaoDinnamus.GerarResultSet("SELECT ISNULL(CP.NOME ,'') NOME FROM CADPRODUTO CP INNER JOIN ITENSGRADEPRODUTO IG ON IG.CODIGO=CP.CHAVEUNICA WHERE IG.CHAVEUNICA=" & IGChaveUnica)
If rst.RecordCount > 0 Then
   If Left(Trim(UCase(nome)), Len(Trim(UCase(nome)))) = Left(Trim(UCase(rst.Fields("nome").Value)), Len(Trim(UCase(nome)))) Then
      ValidarNomeProduto = True
   End If
End If


Erro:

Exit Function
dkfjdkjk:
MsgBox Err.Description

End Function


Function Limpa_Erros_Venda_Orcamento() As Boolean
On Error GoTo Erro
Dim nTotalVenda, nTotalTroca, nDescNota As Double
Dim nSubItensTroca As Currency
With Orcamento
    
    '.DATA1.RecordSource = "SELECT * FROM ITENSORC WHERE CODIGO=" & .datPrimaryRS.Recordset!codigo & " and (codprod is null or codprod=0)"
    '.DATA1.Refresh
    'If .DATA1.Recordset.RecordCount > 0 Then
    '    .DATA1.Recordset.MoveFirst
    '    While .DATA1.Recordset.RecordCount > 0
    '        .DATA1.Recordset.Delete
    '        .DATA1.Recordset.MoveFirst
    '    Wend
   '     End If
    
    AbrirConexaoUniversal True
          
       If VerificarExistemProdutos_ComTrocadosNormal(.datPrimaryRs.Recordset!Codigo) Then
          If VerificaAcesso("TrocaNormal", CInt(CodUsuario), , "TROCA DE PRODUTO - (SEM DEFEITO)") = 0 Then
             MsgBox "Usuário não autorizado a realizar troca de PRODUTO SEM DEFEITO", vbInformation, "Venda"
             Exit Function
          Else
             cnConexaoUniversal.Execute "update itensdevolvidos set CodigoUsuarioAutorizouTroca=" & nUsuarioAutorizador & " where codigo=" & .datPrimaryRs.Recordset!Codigo & " and nomemov='NORMAL'"
          End If
       End If
            
       If VerificarExistemProdutos_ComTrocadosComDefeito(.datPrimaryRs.Recordset!Codigo) Then
          If VerificaAcesso("TrocaDefeito", CInt(CodUsuario), , "TROCA DE PRODUTO - (DEFEITUOSO)") = 0 Then
             MsgBox "Usuário não autorizado a realizar troca de PRODUTO DEFEITUOSO", vbInformation, "Venda"
             Exit Function
         Else
             cnConexaoUniversal.Execute "update itensdevolvidos set CodigoUsuarioAutorizouTroca=" & nUsuarioAutorizador & " where codigo=" & .datPrimaryRs.Recordset!Codigo & " and nomemov='DEFEITO'"
          End If
       End If
    
    
    cnConexaoUniversal.Execute ("delete from itensorc where codigo=" & .datPrimaryRs.Recordset!Codigo & " and (len(rtrim(ltrim(isnull(descricao,''))))=0 or isnull(codprod,0)=0)")
    FechaConexaoUniversal , True
    .data1.RecordSource = "SELECT * FROM ITENSORC WHERE CODIGO=" & .datPrimaryRs.Recordset!Codigo & " order  by idunico"
    .data1.Refresh
    'If .DATA1.Recordset.RecordCount > 0 Then
    '   .DATA1.Recordset.MoveFirst
    '   While Not .DATA1.Recordset.EOF
    '       If IsNull(.DATA1.Recordset!descricao) Then
    '          .DATA1.Recordset.Delete
    '       Else
    '           If Len(Trim(.DATA1.Recordset!descricao)) = 0 Then
    '              .DATA1.Recordset.Delete
    '           End If
    '       End If
    '       .DATA1.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
    '       .DATA1.Recordset.Update
    '       .DATA1.Recordset.MoveNext
    '''
     '   Wend
    'End If
    
    .dbgrid1_KeyUp 13, 0
    
    .ItensADevolver.RecordSource = "SELECT * FROM itensdevolvidos wHERE CODIGO=" & .datPrimaryRs.Recordset!Codigo & " and (codprod is null or codprod=0)"
    .ItensADevolver.Refresh
    If .ItensADevolver.Recordset.RecordCount > 0 Then
        .ItensADevolver.Recordset.MoveFirst
        While .ItensADevolver.Recordset.RecordCount > 0
            .ItensADevolver.Recordset.Delete
            .ItensADevolver.Recordset.MoveFirst
        Wend
    End If
    
    .ItensADevolver.RecordSource = "SELECT * FROM itensdevolvidos WHERE CODIGO=" & .datPrimaryRs.Recordset!Codigo
    .ItensADevolver.Refresh
    If .ItensADevolver.Recordset.RecordCount > 0 Then
        .ItensADevolver.Recordset.MoveFirst
        While Not .ItensADevolver.Recordset.EOF
            If IsNull(.ItensADevolver.Recordset!descricao) Then
               .ItensADevolver.Recordset.Delete
            Else
                If Len(Trim(.ItensADevolver.Recordset!descricao)) = 0 Then
                   .ItensADevolver.Recordset.Delete
                End If
            End If
            .ItensADevolver.Recordset.MoveNext
        Wend
    End If
    
    
    If Not IsNumeric(.txtFields(3)) Then
               MsgBox "Informe um << VENDEDOR >> válido. Corrija o problema e tente novamente", vbInformation, "Dados Inválidos"
        Limpa_Erros_Venda_Orcamento = False
        Exit Function
    End If
    If .txtFields(3) = "0" Or Len(Trim(.dbcombo3)) = 0 Then
        MsgBox "Informe um << VENDEDOR >> válido. Corrija o problema e tente novamente", vbInformation, "Dados Inválidos"
        Limpa_Erros_Venda_Orcamento = False
        Exit Function
    End If
    
    
    If .data1.Recordset.RecordCount = 0 Then
        MsgBox "Orçamento nao pode ser fechado sem itens", vbCritical, "Inconsistencia de Informações"
        Limpa_Erros_Venda_Orcamento = False
        
        Exit Function
    End If
    If CCur(.totalmov) <= 0 And ExistemProdutosCambioNota(CDbl(nCodigoVenda)) Then
        If .gradedevolver.Visible = False And .ItensADevolver.Recordset.RecordCount <= 0 Then
            MsgBox "Operação NÃO pode ser fechada com valor ZERADO ou NEGATIVO ", vbCritical, "Inconsistencia de Informações"
            Limpa_Erros_Venda_Orcamento = False
            Exit Function
        End If
    End If
    If vTipoUsuario <> "vendedor" Then
        If Len(Trim(.vCodigoControleCX)) <= 0 Or IsNull(.vCodigoControleCX) = True Or Len(Trim(CodOperadorCaixa)) <= 0 Or IsNull(CodOperadorCaixa) = True Or Len(Trim(cCodCaixa)) <= 0 Or IsNull(cCodCaixa) = True Then
            MsgBox "Caixa de operação não localizado. Feche o módulo e refaça o procedimento.", vbCritical, "DinamuS - Vendas"
            Limpa_Erros_Venda_Orcamento = False
            Exit Function
        End If
    End If
    With .data5.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                       If !valor <= 0 Then
                          If CCur(Orcamento.totalbruto) > 0 Then
                             MsgBox "Existe pelo menos uma parcela com o valor inválido. Corrija o problema e tente novamente", vbInformation
                             Exit Function
                          End If
                       End If
                      .MoveNext
            Wend
         End If
    End With
    
    If .data1.Recordset.RecordCount = 0 Then
        MsgBox "Não existem itens escolhidos?", vbCritical, "Inconsistencia de Informações"
        Limpa_Erros_Venda_Orcamento = False
        Exit Function
    Else
        .data1.Recordset.MoveFirst
        nTotalVenda = 0
        While Not .data1.Recordset.EOF
        
            If IsNull(.data1.Recordset!Quantidade) = True Or IsNumeric(.data1.Recordset!Quantidade) = False Or .data1.Recordset!Quantidade <= 0 Then
                MsgBox "Campo QUANTIDADE invalida !!!!", vbInformation, "Inconsistencia dos Dados"
                Limpa_Erros_Venda_Orcamento = False
                Exit Function
            End If
            If Not ProdutoCambio(.data1.Recordset!codprod) Then
                If IsNull(.data1.Recordset!Preco) = True Or IsNumeric(.data1.Recordset!Preco) = False Or .data1.Recordset!Preco <= 0 Then
                    MsgBox "Campo PREÇO invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                    Limpa_Erros_Venda_Orcamento = False
                    Exit Function
                End If
            End If
            If IsNull(.data1.Recordset!Total) = True Or IsNumeric(.data1.Recordset!Total) = False Then
                MsgBox "Campo TOTAL invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                Limpa_Erros_Venda_Orcamento = False
                Exit Function
            End If
            
            If Not ValidarNomeProduto(.data1.Recordset.Fields("descricao").Value, .data1.Recordset.Fields("codprod").Value) Then
                MsgBox "O nome do produto [ " & .data1.Recordset.Fields("descricao").Value & " ] não foi validado no item : " & .data1.Recordset.AbsolutePosition, vbExclamation
                '.data1.Recordset.Fields("codprod").Value = 0
                Exit Function
            End If
            
            'Dim cTamanhoDecimais  As String
            
            'cTamanhoDecimais = dDaoDinnamus.GerarResultSet("select isnull(preco_decimais,0) preco_decimais from cadproduto cp inner join itensgradeproduto ig on cp.chaveunica=ig.codigo where ig.chaveunica=" & data1.Recordset.Fields("codprod").Value).Fields("preco_decimais").Value
            
            'If Round2(.data1.Recordset!Preco,cTamanhoDecimais) <>  Then
            
            
            
            'Dim cTipoMetodoCalculoTotal As String
             
            cTipoMetodoCalculoTotal = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("ArredondamentoOuTrucamento").Value), "Arredondamento", Form1.lojaAtual.Recordset.Fields("ArredondamentoOuTrucamento").Value)
             
            nPrecoProdutoComDesconto = Orcamento.RetornaValorDescontoItem(.data1.Recordset!Preco, .data1.Recordset!descp)
            
            If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then

                 Dim nValorSubItem As Currency
                 If Round2((.data1.Recordset!Quantidade * .data1.Recordset!Preco) - IIf(IsNull(.data1.Recordset!descv), 0, .data1.Recordset!descv), 2) = (.data1.Recordset!Quantidade * .data1.Recordset!Preco) - IIf(IsNull(.data1.Recordset!descv), 0, .data1.Recordset!descv) Then
                   nValorSubItem = Round2((.data1.Recordset!Quantidade * .data1.Recordset!Preco) - IIf(IsNull(.data1.Recordset!descv), 0, .data1.Recordset!descv), 2)
                 Else
                   nValorSubItem = (.data1.Recordset!Quantidade * .data1.Recordset!Preco) - IIf(IsNull(.data1.Recordset!descv), 0, .data1.Recordset!descv)
                 End If
                     
                 If cTipoMetodoCalculoTotal = "Arredondamento" Then
                    
                    If Round2(nValorSubItem, 2) <> .data1.Recordset!Total Then
                       MsgBox "Valor do campo TOTAL do ITEM <<" & .data1.Recordset!descricao & ">> não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
                       ConsistenciaDados = 0
                       Exit Function
                    End If
                  Else
                    If CCur(Truncamento(nValorSubItem)) <> .data1.Recordset!Total Then
                       MsgBox "Valor do campo TOTAL do ITEM <<" & .data1.Recordset!descricao & ">> não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
                       ConsistenciaDados = 0
                    End If
                  End If
                
            Else
                
            
               
               nDescontoItem = Round2(CStr((.data1.Recordset!Preco - nPrecoProdutoComDesconto) * .data1.Recordset!Quantidade), 2)
               
               If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then
                  nSubTotalItem = Round2(CStr(nPrecoProdutoComDesconto * .data1.Recordset!Quantidade), Form1.lojaAtual.Recordset!Arredondamento_desc)
               Else
                    
                   If nDescontoItem > 0 Then
                      nSubTotalItem = Int(nPrecoProdutoComDesconto) * .data1.Recordset!Quantidade
                   Else
                      nSubTotalItem = nPrecoProdutoComDesconto * .data1.Recordset!Quantidade
                   End If
               End If
                                   
               If Round2(CStr(nSubTotalItem), 2) <> IIf(IsNull(.data1.Recordset!Total), 0, .data1.Recordset!Total) Then
                   MsgBox "Valor do campo TOTAL do ITEM <<" & .data1.Recordset!descricao & ">> não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
                    ConsistenciaDados = 0
                  Exit Function
                End If
            End If
            nTotalVenda = nTotalVenda + .data1.Recordset!Total '(Round2(.data1.Recordset!quantidade * .data1.Recordset!Preco, 2) - IIf(IsNull(.data1.Recordset!descv), 0, .data1.Recordset!descv))
            .data1.Recordset.MoveNext
        Wend
        
        If CCur(nTotalVenda) <> CCur(.totalbruto) Then
           MsgBox "A SOMATORIA dos itens escolhidos não confere com o TOTAL BRUTO!!!!", vbInformation, "Inconsistencia dos Dados"
           Limpa_Erros_Venda_Orcamento = False
           Exit Function
        End If
      
        nTotalTroca = 0
        If .ItensADevolver.Recordset.RecordCount > 0 Then
            .ItensADevolver.Recordset.MoveFirst
            nTotalTroca = 0
                While Not .ItensADevolver.Recordset.EOF
                If IsNull(.ItensADevolver.Recordset!Quantidade) = True Or IsNumeric(.ItensADevolver.Recordset!Quantidade) = False Or .ItensADevolver.Recordset!Quantidade <= 0 Then
                    MsgBox "Campo QUANTIDADE invalida !!!!", vbInformation, "Inconsistencia dos Dados"
                    Limpa_Erros_Venda_Orcamento = False
                    Exit Function
                End If
                If IsNull(.ItensADevolver.Recordset!Preco) = True Or IsNumeric(.ItensADevolver.Recordset!Preco) = False Or .ItensADevolver.Recordset!Preco <= 0 Then
                    MsgBox "Campo PREÇO invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                    Limpa_Erros_Venda_Orcamento = False
                    Exit Function
                End If
                If IsNull(.ItensADevolver.Recordset!Total) = True Or IsNumeric(.ItensADevolver.Recordset!Total) = False Then
                    MsgBox "Campo TOTAL invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                    Limpa_Erros_Venda_Orcamento = False
                    Exit Function
                End If
     
            If Not ValidarNomeProduto(.ItensADevolver.Recordset.Fields("descricao").Value, .ItensADevolver.Recordset.Fields("codprod").Value) Then
                MsgBox "O nome do produto [ " & .data1.Recordset.Fields("descricao").Value & " ] não foi validado no item : " & .data1.Recordset.AbsolutePosition, vbExclamation
                '.ItensADevolver.Recordset.Fields("codprod").Value = 0
                Exit Function
            End If

                
                If cTipoMetodoCalculoTotal = "Arredondamento" Then
                    nSubTotalItem = (.ItensADevolver.Recordset!Quantidade * .ItensADevolver.Recordset!Preco) - IIf(IsNull(.ItensADevolver.Recordset!descv) Or IsNumeric(.ItensADevolver.Recordset!descv) = False, 0, .ItensADevolver.Recordset!descv)
                Else
                    nSubTotalItem = Truncamento(.ItensADevolver.Recordset!Quantidade * .ItensADevolver.Recordset!Preco) - IIf(IsNull(.ItensADevolver.Recordset!descv) Or IsNumeric(.ItensADevolver.Recordset!descv) = False, 0, .ItensADevolver.Recordset!descv)
                End If
                
                If Form1.lojaAtual.Recordset!Arredondamento_desc = 0 And .ItensADevolver.Recordset!descv > 0 Then
                   nSubTotalItem = Int(nSubTotalItem)
                End If
                If nSubTotalItem <> .ItensADevolver.Recordset!Total Then
                   MsgBox "Valor do campo TOTAL do ITEM devolvido não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
                   Limpa_Erros_Venda_Orcamento = False
                   Exit Function
                End If
                nTotalTroca = nTotalTroca + nSubTotalItem
                .ItensADevolver.Recordset.MoveNext
            Wend
            
            If CCur(.totalbruto2) <> CCur(nTotalTroca) Then
               MsgBox "O TOTAL BRUTO não confere com o TOTAL LIQUIDO!!!!", vbInformation, "Inconsistencia dos Dados"
               Limpa_Erros_Venda_Orcamento = False
               Exit Function
            End If
        End If
        
        If .DescNota = "" Then
           nDescNota = 0
        Else
           nDescNota = CCur(.DescNota)
        End If


        Dim descAtacado As Currency
        
        If .StatusDescontoAtacado() Then
            descAtacado = .CalcularDescontoAtacado(.datPrimaryRs.Recordset!Codigo)
        End If
        
        If (CCur(.totalbruto) - CCur(.totalbruto2)) - CCur(IIf(Len(Trim(nDescNota)) <= 0 Or IsNumeric(nDescNota) = False Or CCur(nDescNota) < 0, 0, nDescNota)) - CCur(IIf(.mskFracao = "", 0, .mskFracao)) - descAtacado <> CCur(.totalmov) Then
           MsgBox "O TOTAL GERAL nao confere !!!!", vbInformation, "Inconsistencia dos Dados"
           Limpa_Erros_Venda_Orcamento = False
           Exit Function
        End If
        
        Dim rstTmpAbrirCx As New ADODB.Recordset
        
        Set rstTmpAbrirCx = .dDaoDinnamus.GerarResultSet("select * from abrircaixa where controlecx='" & .vCodigoControleCX & "' and tipooperacao='F'")
    
        If rstTmpAbrirCx.RecordCount > 0 Then
           MsgBox "O caixa atual esta fechado", vbInformation, "Caixa fechado"
           Limpa_Erros_Venda_Orcamento = False
           Exit Function
        End If
    
       
   
        
        
    End If
    
End With

Limpa_Erros_Venda_Orcamento = True
    
Exit Function
Erro:
MsgBox Err.Description

Limpa_Erros_Venda_Orcamento = False

End Function

Public Function Fecha_Venda_Orcamento(cControleCX As String) As Boolean
On Error GoTo Erro

 

With Orcamento
     .data5.Refresh
     If .data5.Recordset.RecordCount = 0 And Orcamento.tipodocumento <> "OUTRAS OP" Then
        If .gradedevolver.Visible = False And .ItensADevolver.Recordset.RecordCount <= 0 Then
            MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Venda"
            Fecha_Venda_Orcamento = False
            Exit Function
        End If
    End If

    If .gradedevolver.Visible = True And .ItensADevolver.Recordset.RecordCount > 0 And CCur(.totalmov) <= 0 Then
        'Se a venda for uma troca com o valor total <=0
        If Efetiva_Troca_Rapida = False Then
            Fecha_Venda_Orcamento = False
            Exit Function
        End If
    Else
        If .data1.Recordset.AbsolutePosition + 1 > 0 Then
           .data1.Recordset.Update
        End If
        nJuros = IIf(IsNull(Form1.lojaAtual.Recordset!juros), 0, Form1.lojaAtual.Recordset!juros)
        nIncidencia = IIf(IsNull(Form1.lojaAtual.Recordset!Incidencia), 0, Form1.lojaAtual.Recordset!Incidencia)
        nTipo = IIf(IsNull(Form1.lojaAtual.Recordset!TIPO), 0, Form1.lojaAtual.Recordset!TIPO)
        Dim CodigoVenda As Double
        .data5.Recordset.MoveFirst
        
        CodigoVenda = .data5.Recordset.Fields("codigo").Value
        
        While Not .data5.Recordset.EOF
            If IsNull(.data5.Recordset!controleCx) Then
                vResposta = False
                vTentativas = 0
                If .data5.Recordset!destino = "A Receber & Crediario" Then
                    DoEvents
                    If Efetiva_Crediario(CDbl(nIncidencia), CDbl(nJuros), CStr(nTipo), cControleCX, Nothing) = False Then
                        TerminaConexao True
                        Fecha_Venda_Orcamento = False
                        Exit Function
                    End If
                ElseIf .data5.Recordset!destino = "Cartao de Credito" Then
                    DoEvents
                    If Efetiva_Cartao(cControleCX) = False Then
                        TerminaConexao True
                        Fecha_Venda_Orcamento = False
                        Exit Function
                    End If
                ElseIf .data5.Recordset!destino = "Cheques Recebidos" Then
                    DoEvents
                    If Efetiva_Cheque(cControleCX) = False Then
                        TerminaConexao True
                        Fecha_Venda_Orcamento = False
                        Exit Function
                    End If
                ElseIf .data5.Recordset!destino = "Caixa" Then
                    DoEvents
                    'If Efetiva_Dinheiro(cControleCx, , , , IIf(.data5.Recordset!Destino = "** CONDICIONAL **", True, False)) = False Then
                    '    TerminaConexao True
                     '   Fecha_Venda_Orcamento = False
                    '    Exit Function
                    ' End If
                    
                End If
          End If
          If Not .data5.Recordset.EOF Then
            .data5.Recordset.MoveNext
          End If
         Wend
         
         If Not verificarCrediario(CodigoVenda) Then
            MsgBox "Não foi possível gerar o crediario. Repita a operação", vbExclamation
            Exit Function
         End If
 
    End If
    .dbcombo1 = IIf(IsNull(.datPrimaryRs.Recordset!cliente) Or Len(Trim(.datPrimaryRs.Recordset!cliente)) <= 0, "", .datPrimaryRs.Recordset!cliente)
End With

    Fecha_Venda_Orcamento = True

Exit Function
Erro:
MsgBox "Erro ao efetivar formas de pagamento." & Err.Description, vbCritical, "Automação DinnamuS"
Fecha_Venda_Orcamento = False
End Function
Private Function verificarCrediario(CodigoVenda As Double) As Boolean
On Error GoTo Erro

If cnConexaoUniversal.Execute("select 1 from dadosorc do , parcorc po where do.codigo=po.codigo and po.destino='A Receber & Crediario' and do.codigo=" & CodigoVenda).RecordCount > 0 Then
  
  If cnConexaoUniversal.Execute("select 1 from dadosorc do , parcorc po where do.codigo=po.codigo  and po.destino='A Receber & Crediario' and do.codigo=" & CodigoVenda & " having count(*) = (select count(*) from areceber where titulo='" & CodigoVenda & "')").RecordCount > 0 Then
     verificarCrediario = True
  Else
     verificarCrediario = False
  End If
Else
   verificarCrediario = True
End If

Exit Function
Erro:
MsgBox Err.Description
End Function


Public Function Fecha_Venda_Orcamento_Unificado(cControleCX As String) As Boolean
On Error GoTo Erro

 

With unificacao
     .data5.Refresh
     If .data5.Recordset.RecordCount = 0 Then
        MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Venda"
        Fecha_Venda_Orcamento_Unificado = False
        Exit Function
    End If
    
    nJuros = IIf(IsNull(Form1.lojaAtual.Recordset!juros), 0, Form1.lojaAtual.Recordset!juros)
    nIncidencia = IIf(IsNull(Form1.lojaAtual.Recordset!Incidencia), 0, Form1.lojaAtual.Recordset!Incidencia)
    nTipo = IIf(IsNull(Form1.lojaAtual.Recordset!TIPO), 0, Form1.lojaAtual.Recordset!TIPO)

    .data5.Recordset.MoveFirst
    While Not .data5.Recordset.EOF
        If IsNull(.data5.Recordset!controleCx) Then
            vResposta = False
            vTentativas = 0
            If .data5.Recordset!destino = "A Receber & Crediario" Then
                DoEvents
                If Efetiva_Crediario(CDbl(nIncidencia), CDbl(nJuros), CStr(nTipo), cControleCX, unificacao, , , True) = False Then
                    Exit Function
                End If
            ElseIf .data5.Recordset!destino = "Cartao de Credito" Then
                DoEvents
                If Efetiva_Cartao(cControleCX, unificacao, , , True) = False Then
                   Exit Function
                End If
            ElseIf .data5.Recordset!destino = "Cheques Recebidos" Then
                DoEvents
                If Efetiva_Cheque(cControleCX, unificacao, , , True) = False Then
                    Exit Function
                End If
            End If
      End If
      If Not .data5.Recordset.EOF Then
        .data5.Recordset.MoveNext
      End If
     Wend


    .dbcombo1 = IIf(IsNull(.datPrimaryRs.Recordset!cliente) Or Len(Trim(.datPrimaryRs.Recordset!cliente)) <= 0, "", .datPrimaryRs.Recordset!cliente)
End With

    Fecha_Venda_Orcamento_Unificado = True

Exit Function
Erro:
MsgBox "Erro ao efetivar formas de pagamento." & Err.Description, vbCritical, "Automação DinnamuS"
 
End Function


Public Function Efetiva_Troca_Rapida() As Boolean
On Error GoTo Erro

With Orcamento
    If .data5.Recordset.RecordCount > 0 Then
        While Not .data5.Recordset.EOF
            .data5.Recordset.Delete
            .data5.Recordset.MoveFirst
        Wend
    End If
    .data5.Recordset.AddNew
    .data5.Recordset!Idunico = GerarNovoCodigoTabela(.data5.ConnectionString, "pagtoorc")
    .data5.Recordset!Codigo = .txtFields(0).Text
    .data5.Recordset!CodForma = ""
    .data5.Recordset!GRUPOFORMA = "Troca"
    .data5.Recordset!Forma = ""
    .data5.Recordset!datafat = date
    .data5.Recordset!valor = 0
    .data5.Recordset!dias = 0
    .data5.Recordset.Update
    .datPrimaryRs.Recordset!valor = 0
    .datPrimaryRs.Recordset!totalbruto = 0
End With

Efetiva_Troca_Rapida = True

Exit Function
Erro:
MsgBox "Erro ao criar parcelas de troca." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
Efetiva_Troca_Rapida = False
End Function



Public Function Efetiva_Itens_Orcamento(Optional bVendaCondicional As Boolean, Optional nCodigoVendedor As Double, Optional nLoja As Integer, Optional dDataComissao As Date, Optional frmOwner As Form, Optional cRecebido As String, Optional nTotalBruto As Currency, Optional nDescontoOp As Currency) As Boolean
On Error GoTo Erro

    If cRecebido = "S" Then
        Efetiva_Itens_Orcamento = True
        Exit Function
    End If
    
    Dim nLiquido As Currency
    Dim nCusto As Currency
    If frmOwner Is Nothing Then
        Set frmOwner = Orcamento
        nValorDesconto = 0
        nPercDesconto = 0
        tipodoc = UCase(frmOwner.tipodocumento)
        If Len(Trim(frmOwner.DescNota)) > 0 Then
           If IsNumeric(frmOwner.DescNota) Then
              nValorDesconto = CCur(IIf(IsNull(frmOwner.DescNota) Or Len(Trim(frmOwner.DescNota)) <= 0, 0, frmOwner.DescNota))
              nPercDesconto = Round2(CStr((nValorDesconto / CCur(frmOwner.totalbruto)) * 100), 2)
              nPercDescontoNota = CCur(IIf(IsNull(frmOwner.Perdescnota) Or Len(Trim(frmOwner.Perdescnota)) <= 0, 0, frmOwner.Perdescnota))
              
           Else
              nValorDesconto = 0
              nPercDesconto = 0
              
           End If
        End If

    Else
            nValorDesconto = nDescontoOp
            nPercDesconto = Round2(CStr((nValorDesconto / nTotalBruto) * 100), 2)
            'nPercDescontoNota = CCur(IIf(IsNull(.Perdescnota) Or Len(Trim(.Perdescnota)) <= 0, 0, .Perdescnota))
            tipodoc = "Orcamento"
            
    End If
    
    
    With frmOwner
        
        If .data1.Recordset.RecordCount > 0 Then
            .data1.Recordset.MoveFirst
            
            While Not .data1.Recordset.EOF
                If .ItensADevolver.Recordset.RecordCount > 0 Then
                    Dim nPercDescontoCusto As Currency
                    
                    
                    nLiquido = Round2(CStr(Val(.totalmov) / Val(.data1.Recordset.RecordCount)), 2)
                    nCusto = .data1.Recordset!CUSTO * .data1.Recordset!Quantidade
                    nPercDescontoCusto = 0
                    If (CCur(.totalbruto2) / CCur(.totalbruto) + nDescontoOp) <> 1 Then
                        nPercDescontoCusto = 100 - CCur(.totalbruto2) / (CCur(.totalbruto) - nDescontoOp)
                    Else
                        nPercDescontoCusto = 100
                    End If
                    
                    nCusto = nCusto - Round2(CStr((nCusto * (nPercDescontoCusto / 100))), 2)
                    
                    
                    
                    'Debug.Print "Codprod " & .data1.Recordset!codprod
                    'Debug.Print "Liquido " & nLiquido
                    'Debug.Print "Custo   " & nCusto
                    'Debug.Print ""
                Else
                    nCusto = Atendimento_PrecoDeCusto(.data1.Recordset!codprod) * .data1.Recordset!Quantidade
                    If nPercDesconto = 0 Then
                       nLiquido = IIf(IsNull(.data1.Recordset!Total), 0, .data1.Recordset!Total)
                       
                    Else
                       nLiquido = .data1.Recordset!Total - Round2(CStr((.data1.Recordset!Total * (nPercDesconto / 100))), 2)
                       nCusto = nCusto - Round2(CStr((nCusto * (nPercDesconto / 100))), 2)
                       'nCusto = Atendimento_PrecoDeCusto(.data1.Recordset!codprod) * .data1.Recordset!Quantidade
                       
                    End If
                    
                    nLiquido = nLiquido - cnConexaoUniversal.Execute("select isnull(descatacadoitem,0) descatacadoitem  from itensorc where idunico=" & .data1.Recordset!Idunico).Fields("descatacadoitem").Value
                    
                    'nCusto = Atendimento_PrecoDeCusto(.data1.Recordset!codprod) * .data1.Recordset!Quantidade
                End If
                
                If Not Atendimento_AtualizaLiquido_Custo_Itensorc(.data1.Recordset!Idunico, nLiquido, nCusto, .datPrimaryRs.Recordset!Codigo, , nCodigoVendedor, nLoja, bVendaCondicional, .data1.Recordset!codprod, UCase(tipodoc), dDataComissao) Then
                    Exit Function
                End If
                                                     
                .data1.Recordset.MoveNext
                
            Wend
        End If
    End With
    
    Efetiva_Itens_Orcamento = True
    
 
Exit Function
Erro:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Efetiva_Itens_Orcamento", vbInformation

End Function

Public Function Efetiva_Itens_Orcamento_unificado(Optional bVendaCondicional As Boolean, Optional nCodigoVendedor As Double, Optional nLoja As Integer, Optional dDataComissao As Date, Optional frmOwner As Form, Optional nTotalBruto As Currency, Optional nDescontoOp As Currency) As Boolean
On Error GoTo Erro
    Dim nLiquido As Currency
    Dim nCusto As Currency
    Dim nCodigoVendaNota As Double
    
    If frmOwner Is Nothing Then
        Set frmOwner = Orcamento
        nValorDesconto = 0
        nPercDesconto = 0
        nCodigoVendaNota = frmOwner.datPrimaryRs.Recordset!Codigo
        If Len(Trim(frmOwner.DescNota)) > 0 Then
           If IsNumeric(frmOwner.DescNota) Then
              nValorDesconto = CCur(IIf(IsNull(frmOwner.DescNota) Or Len(Trim(frmOwner.DescNota)) <= 0, 0, frmOwner.DescNota))
              nPercDesconto = CCur(IIf(IsNull(frmOwner.Perdescnota) Or Len(Trim(frmOwner.Perdescnota)) <= 0, 0, frmOwner.Perdescnota))
           Else
              nValorDesconto = 0
              nPercDesconto = 0
           End If
        End If
        tipodoc = UCase(frmOwner.tipodocumento)
    Else
            nCodigoVendaNota = frmOwner.data1.Recordset!Codigo
            nValorDesconto = nDescontoOp
            nPercDesconto = 0
            If nTotalBruto > 0 Then
            nPercDesconto = Round2(CStr((nValorDesconto / nTotalBruto) * 100), 2)
            End If
            'nPercDescontoNota = CCur(IIf(IsNull(.Perdescnota) Or Len(Trim(.Perdescnota)) <= 0, 0, .Perdescnota))
            tipodoc = "Orcamento"
    End If
    
    With frmOwner
        
        
        If .data1.Recordset.RecordCount > 0 Then
            .data1.Recordset.MoveFirst
            While Not .data1.Recordset.EOF
                
                If nPercDesconto = 0 Then
                   nLiquido = IIf(IsNull(.data1.Recordset!Total), 0, .data1.Recordset!Total)
                Else
                   nLiquido = .data1.Recordset!Total - Round2((.data1.Recordset!Total * nPercDesconto) / 100, 2)
                End If
                nCusto = Atendimento_PrecoDeCusto(.data1.Recordset!codprod) * .data1.Recordset!Quantidade
                 
                If Not Atendimento_AtualizaLiquido_Custo_Itensorc(.data1.Recordset!Idunico, nLiquido, nCusto, nCodigoVendaNota, , nCodigoVendedor, nLoja, bVendaCondicional, .data1.Recordset!codprod, UCase(tipodoc), dDataComissao) Then
                    Exit Function
                End If
                                                     
                .data1.Recordset.MoveNext
            Wend
        End If
    End With
    
    Efetiva_Itens_Orcamento_unificado = True
    
 
Exit Function
Erro:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Efetiva_Itens_Orcamento", vbInformation
 Resume Next
End Function

