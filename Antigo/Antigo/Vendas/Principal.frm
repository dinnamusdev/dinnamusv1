VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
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
   LinkTopic       =   "Form1"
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
      TabIndex        =   8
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
      TextColor       =   14737632
      Object.ToolTipText     =   ""
      MousePointer    =   1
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
   Begin VB.TextBox CODCAIXA 
      Height          =   285
      Left            =   4440
      TabIndex        =   2
      Top             =   510
      Visible         =   0   'False
      Width           =   435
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
   Begin MSAdodcLib.Adodc camposnovos 
      Height          =   330
      Left            =   120
      Top             =   480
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from camposnovostef"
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
      TabIndex        =   7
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
      TabIndex        =   5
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
      TabIndex        =   6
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
      TabIndex        =   4
      Top             =   330
      Width           =   735
   End
   Begin VB.Label texto 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0055D7F7&
      Height          =   270
      Left            =   8760
      TabIndex        =   3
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
Public cPorta As String
Public vECF As String
Public ControleTEF As String
Public nLetra As Integer
Public CodUsuario As String
Public CodOperadorCaixa As String
Public CodVendaCaixa As String
Public vPrimeiraCarga As String
Public vNomeUsuario As String
Public vNomeUsuarioCaixa As String
Public vNomeLoja As String
Public vCodigoLoja As Integer
Public vTipoUsuario As String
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
            Form1.ControleTEF = vArr(0)
            Form1.EoPai = vArr(1)
            Form1.CODCAIXA = vArr(2)
            Form1.cPorta = vArr(3)
            Form1.vECF = vArr(4)
            Form1.nLetra = vArr(5)
            Form1.CodUsuario = vArr(6)
            Form1.CodOperadorCaixa = vArr(7)
            Form1.vPrimeiraCarga = vArr(8)
            Form1.vNomeUsuario = vArr(9)
            Form1.vNomeUsuarioCaixa = vArr(10)
            Form1.vNomeLoja = vArr(11)
            Form1.vCodigoLoja = vArr(12)
            Form1.vTipoUsuario = vArr(13)
            Form1.vFormulario = vArr(14)
            Form1.CodVendaCaixa = vArr(15)
            
            If Len(Trim(Form1.vFormulario)) <= 0 Then
                MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
                End
            End If
            
            If Form1.vTipoUsuario = "Gerente" Or Form1.vTipoUsuario = "Caixa" Or Form1.vTipoUsuario = "Caixa_Liberado" Then
                UsuarioCaixa = True
                CodUsuarioCaixa = Val(Form1.CodOperadorCaixa)
                CodUsuarioCaixaVenda = Val(Form1.CodVendaCaixa)
            End If
            If Form1.vFormulario = "Venda" Or Form1.vFormulario = "Orçamento" Then
                If Len(Trim(Form1.CODCAIXA)) <= 0 Or Len(Trim(Form1.CodUsuario)) <= 0 Or Len(Trim(Form1.CodOperadorCaixa)) <= 0 Then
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
    
    Form1.lojaAtual.RecordSource = "select * from lojas where codigo=" & Form1.vCodigoLoja
    Form1.lojaAtual.Refresh
    
    If Len(Trim(vFormulario)) > 0 And aberto = False Then
        aberto = True
        If vFormulario = "Orçamento" Then
            Orcamento.tipodocumento = "Orçamento"
            Orcamento.Show 1
            End
        ElseIf vFormulario = "Venda" Then
            Orcamento.tipodocumento = "Venda"
            Orcamento.Show 1
            End
        ElseIf vFormulario = "Cotação" Then
            Orcamento.tipodocumento = "Cotação"
            Orcamento.Show 1
            If Form1.vTipoUsuario = "vendedor" Then
                Dim ValRet
                Dim vStr As String
                vStr = CurDir & "\Dinnamus.exe "
                ValRet = Shell(vStr & " Carregando_pela_segunda_vez", vbNormalFocus)
                End
            End If
            End
        ElseIf vFormulario = "Unificado" Then
            unificacao.Show 1
            End
        ElseIf vFormulario = "Resumo_Caixa" Then
            ConsultaCaixa.Show 1
            End
        ElseIf vFormulario = "Controle_Caixa" Then
            Caixa.Show 1
            End
        ElseIf vFormulario = "DebitoCliente" Then
            DebitoCliente.Show 1
            End
        ElseIf vFormulario = "ConfiguradorLayOut" Then
            ConfiguradorLayOut.Show 1
            End
        ElseIf vFormulario = "frmConsultaFinanceira" Then
            frmConsultaFinanceira.Show 1
            End
             
        ElseIf vFormulario = "ImpRelOrc" Then
            ImpRelOrc.Show 1
            End
        ElseIf vFormulario = "FrmServicos" Then
            frmServicos.Show 1
            End
        ElseIf vFormulario = "CadRespServ" Then
            CadRespServ.Show 1
            End
        ElseIf vFormulario = "CotCanceladas" Then
            CotCanceladas.Show 1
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
        ElseIf vFormulario = "frmAgenda" Then
            frmAgenda.Show 1
            End
        ElseIf vFormulario = "ConsultarEstoque" Then
            ConsultarEstoque.Show 1
            End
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
MsgBox Err.Description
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
  If Form1.vECF = "Bematech MP20 FII" Or Form1.vECF = "Bematech MP20 FI" Then
     nRet = Bematech_FI_CancelaCupom()
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
     
  ElseIf Form1.vECF = "Corisco" Then
          Dim T As String
          Dim status As String
          T = ""
          status = CTV3.CancelarCupom("0", T)
  
  ElseIf Form1.vECF = "Daruma" Then
        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_CancelaCupom
        nRet3 = Daruma_FI_FechaPortaSerial
        
  ElseIf Form1.vECF = "NCR" Then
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

Public Sub LeituraX()
On Error GoTo asksadjkas

Me.Caption = "Leitura X"
'Me.Refresh

If MsgBox("Confirma a Emissão da LEITURA X ?", vbYesNo, "Leitura X") = vbYes Then
    If Form1.vECF = "Bematech MP20 FII" Or Form1.vECF = "Bematech MP20 FI" Then
        nRet = Bematech_FI_LeituraX()
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    
    ElseIf Form1.vECF = "Corisco" Then
        Dim cLeituraX As String
        Dim cMens As String

        status = CTV3.LeituraX("0", cLeituraX, cMens)
        MsgBox cLeituraX
          
    ElseIf Form1.vECF = "NCR" Then
        
        nRet = NCR_AbrePortaSerial()
        djkas = NCR_LeituraX()

    ElseIf Form1.vECF = "Daruma" Then
        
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

Public Sub reducaoZ()
On Error GoTo sdsdajsdhasj

Me.Caption = "Redução Z"
'Me.Refresh

If MsgBox("Confirma a Emissão da REDUÇÃO Z ?", vbYesNo, "Redução Z") = vbYes Then
    If Form1.vECF = "Bematech MP20 FII" Or Form1.vECF = "Bematech MP20 FI" Then
        nRet = Bematech_FI_ReducaoZ("", "")
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
   
    ElseIf Form1.vECF = "Corisco" Then
        Dim cREducaoZ As String
        Dim cMens  As String
        status = CTV3.FecharECF("1", cREducaoZ, cMens)
        MsgBox cREducaoZ
    
    ElseIf Form1.vECF = "NCR" Then
        nRet = NCR_AbrePortaSerial()
        dDataInicial = InputBox("Data Inicial", "Redução Z")
        dDataFinal = InputBox("Data Final", "Redução Z")
        If Not IsDate(dDataFinal) Or Not IsDate(dDataInicial) Then Exit Sub
        
        ret = NCR_ReducaoZ(dDataInicial, dDataFinal)
    
    ElseIf Form1.vECF = "Daruma" Then

        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_ReducaoZ(Format(Date, "ddmmyy"), Format(Time, "hhmmss"))
        nRet3 = Daruma_FI_FechaPortaSerial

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

If MsgBox("Deseja encerra as atividades da impressora Fiscal no dia " & Date, vbYesNo, "Encerramento da Atividades ECF") = vbYes Then
   If Form1.vECF = "NCR" Then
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
                Form1.vECF = IIf(IsNull(.Recordset!impressorafiscal), "", Trim(.Recordset!impressorafiscal))
                Form1.cPorta = IIf(IsNull(.Recordset!Porta), "", Trim(.Recordset!Porta))
                Form1.ControleTEF = IIf(IsNull(.Recordset!AbilitarTEF) Or .Recordset!AbilitarTEF = 0, "", "S")
            Else
                Form1.vECF = ""
                Form1.cPorta = ""
                Form1.ControleTEF = ""
            End If
        End With
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Function Limpa_Erros_Venda_Orcamento() As Boolean
On Error GoTo Erro
Dim nTotalVenda, nTotalTroca, nDescNota As Double

With Orcamento
    
    .Data1.RecordSource = "SELECT * FROM ITENSORC WHERE CODIGO=" & .datPrimaryrs.Recordset!Codigo & " and (codprod is null or codprod=0)"
    .Data1.Refresh
    If .Data1.Recordset.RecordCount > 0 Then
        .Data1.Recordset.MoveFirst
        While .Data1.Recordset.RecordCount > 0
            .Data1.Recordset.Delete
            .Data1.Recordset.MoveFirst
        Wend
    End If
    
    .Data1.RecordSource = "SELECT * FROM ITENSORC WHERE CODIGO=" & .datPrimaryrs.Recordset!Codigo
    .Data1.Refresh
    If .Data1.Recordset.RecordCount > 0 Then
       .Data1.Recordset.MoveFirst
       While Not .Data1.Recordset.EOF
           If IsNull(.Data1.Recordset!descricao) Then
              .Data1.Recordset.Delete
           Else
               If Len(Trim(.Data1.Recordset!descricao)) = 0 Then
                  .Data1.Recordset.Delete
               End If
           End If
           .Data1.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
           .Data1.Recordset.Update
           .Data1.Recordset.MoveNext
       Wend
    End If
    
    .itensadevolver.RecordSource = "SELECT * FROM itensdevolvidos wHERE CODIGO=" & .datPrimaryrs.Recordset!Codigo & " and (codprod is null or codprod=0)"
    .itensadevolver.Refresh
    If .itensadevolver.Recordset.RecordCount > 0 Then
        .itensadevolver.Recordset.MoveFirst
        While .itensadevolver.Recordset.RecordCount > 0
            .itensadevolver.Recordset.Delete
            .itensadevolver.Recordset.MoveFirst
        Wend
    End If
    
    .itensadevolver.RecordSource = "SELECT * FROM itensdevolvidos WHERE CODIGO=" & .datPrimaryrs.Recordset!Codigo
    .itensadevolver.Refresh
    If .itensadevolver.Recordset.RecordCount > 0 Then
        .itensadevolver.Recordset.MoveFirst
        While Not .itensadevolver.Recordset.EOF
            If IsNull(.itensadevolver.Recordset!descricao) Then
               .itensadevolver.Recordset.Delete
            Else
                If Len(Trim(.itensadevolver.Recordset!descricao)) = 0 Then
                   .itensadevolver.Recordset.Delete
                End If
            End If
            .itensadevolver.Recordset.MoveNext
        Wend
    End If
    
    If Len(.txtFields(3)) = 0 Then
        MsgBox "Informe o VENDEDOR", vbCritical, "Inconsistencia de Informações"
        Limpa_Erros_Venda_Orcamento = False
        Exit Function
    End If
    If .Data1.Recordset.RecordCount = 0 Then
        MsgBox "Orçamento nao pode ser fechado sem itens", vbCritical, "Inconsistencia de Informações"
        Limpa_Erros_Venda_Orcamento = False
        Exit Function
    End If
    If CCur(.totalmov) <= 0 Then
        If .gradedevolver.Visible = False And .itensadevolver.Recordset.RecordCount <= 0 Then
            MsgBox "Operação NÃO pode ser fechada com valor ZERADO ou NEGATIVO ", vbCritical, "Inconsistencia de Informações"
            Limpa_Erros_Venda_Orcamento = False
            Exit Function
        End If
    End If
    If Form1.vTipoUsuario <> "vendedor" Then
        If Len(Trim(.vCodigoControleCX)) <= 0 Or IsNull(.vCodigoControleCX) = True Or Len(Trim(Form1.CodOperadorCaixa)) <= 0 Or IsNull(Form1.CodOperadorCaixa) = True Or Len(Trim(Form1.CODCAIXA)) <= 0 Or IsNull(Form1.CODCAIXA) = True Then
            MsgBox "Caixa de operação não localizado. Feche o módulo e refaça o procedimento.", vbCritical, "DinamuS - Vendas"
            Limpa_Erros_Venda_Orcamento = False
            Exit Function
        End If
    End If
    If .Data1.Recordset.RecordCount = 0 Then
        MsgBox "Não existem itens escolhidos?", vbCritical, "Inconsistencia de Informações"
        Limpa_Erros_Venda_Orcamento = False
        Exit Function
    Else
        .Data1.Recordset.MoveFirst
        nTotalVenda = 0
        While Not .Data1.Recordset.EOF
            If IsNull(.Data1.Recordset!quantidade) = True Or IsNumeric(.Data1.Recordset!quantidade) = False Or .Data1.Recordset!quantidade <= 0 Then
                MsgBox "Campo QUANTIDADE invalida !!!!", vbInformation, "Inconsistencia dos Dados"
                Limpa_Erros_Venda_Orcamento = False
                Exit Function
            End If
            If IsNull(.Data1.Recordset!Preco) = True Or IsNumeric(.Data1.Recordset!Preco) = False Or .Data1.Recordset!Preco <= 0 Then
                MsgBox "Campo PREÇO invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                Limpa_Erros_Venda_Orcamento = False
                Exit Function
            End If
            If IsNull(.Data1.Recordset!Total) = True Or IsNumeric(.Data1.Recordset!Total) = False Then
                MsgBox "Campo TOTAL invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                Limpa_Erros_Venda_Orcamento = False
                Exit Function
            End If
            If (.Data1.Recordset!quantidade * .Data1.Recordset!Preco) - IIf(IsNull(.Data1.Recordset!descv) Or IsNumeric(.Data1.Recordset!Total) = False, 0, .Data1.Recordset!descv) <> .Data1.Recordset!Total Then
               MsgBox "Valor do campo TOTAL do ITEM não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
               ConsistenciaDados = 0
               Exit Function
            End If
            nTotalVenda = nTotalVenda + ((.Data1.Recordset!quantidade * .Data1.Recordset!Preco) - IIf(IsNull(.Data1.Recordset!descv), 0, .Data1.Recordset!descv))
            .Data1.Recordset.MoveNext
        Wend
        
        If CCur(nTotalVenda) <> CCur(.totalbruto) Then
           MsgBox "A SOMATORIA dos itens escolhidos não confere com o TOTAL BRUTO!!!!", vbInformation, "Inconsistencia dos Dados"
           Limpa_Erros_Venda_Orcamento = False
           Exit Function
        End If
      
        nTotalTroca = 0
        If .itensadevolver.Recordset.RecordCount > 0 Then
            .itensadevolver.Recordset.MoveFirst
            nTotalTroca = 0
                While Not .itensadevolver.Recordset.EOF
                If IsNull(.itensadevolver.Recordset!quantidade) = True Or IsNumeric(.itensadevolver.Recordset!quantidade) = False Or .itensadevolver.Recordset!quantidade <= 0 Then
                    MsgBox "Campo QUANTIDADE invalida !!!!", vbInformation, "Inconsistencia dos Dados"
                    Limpa_Erros_Venda_Orcamento = False
                    Exit Function
                End If
                If IsNull(.itensadevolver.Recordset!Preco) = True Or IsNumeric(.itensadevolver.Recordset!Preco) = False Or .itensadevolver.Recordset!Preco <= 0 Then
                    MsgBox "Campo PREÇO invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                    Limpa_Erros_Venda_Orcamento = False
                    Exit Function
                End If
                If IsNull(.itensadevolver.Recordset!Total) = True Or IsNumeric(.itensadevolver.Recordset!Total) = False Then
                    MsgBox "Campo TOTAL invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                    Limpa_Erros_Venda_Orcamento = False
                    Exit Function
                End If
                If (.itensadevolver.Recordset!quantidade * .itensadevolver.Recordset!Preco) - IIf(IsNull(.itensadevolver.Recordset!descv) Or IsNumeric(.itensadevolver.Recordset!descv) = False, 0, .itensadevolver.Recordset!descv) <> .itensadevolver.Recordset!Total Then
                   MsgBox "Valor do campo TOTAL do ITEM não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
                   Limpa_Erros_Venda_Orcamento = False
                   Exit Function
                End If
                nTotalTroca = nTotalTroca + ((.itensadevolver.Recordset!quantidade * .itensadevolver.Recordset!Preco) - IIf(IsNull(.itensadevolver.Recordset!descv), 0, .itensadevolver.Recordset!descv))
                .itensadevolver.Recordset.MoveNext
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

        If (CCur(.totalbruto) - CCur(.totalbruto2)) - CCur(IIf(Len(Trim(nDescNota)) <= 0 Or IsNumeric(nDescNota) = False Or CCur(nDescNota) < 0, 0, nDescNota)) <> CCur(.totalmov) Then
           MsgBox "O TOTAL GERAL nao confere !!!!", vbInformation, "Inconsistencia dos Dados"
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
     If .data5.Recordset.RecordCount = 0 Then
        If .gradedevolver.Visible = False And .itensadevolver.Recordset.RecordCount <= 0 Then
            MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Venda"
            Fecha_Venda_Orcamento = False
            Exit Function
        End If
    End If

    If .gradedevolver.Visible = True And .itensadevolver.Recordset.RecordCount > 0 And CCur(.totalmov) <= 0 Then
        'Se a venda for uma troca com o valor total <=0
        If Efetiva_Troca_Rapida = False Then
            Fecha_Venda_Orcamento = False
            Exit Function
        End If
    Else
        If .Data1.Recordset.AbsolutePosition + 1 > 0 Then
           .Data1.Recordset.Update
        End If
        nJuros = IIf(IsNull(Form1.lojaAtual.Recordset!juros), 0, Form1.lojaAtual.Recordset!juros)
        nIncidencia = IIf(IsNull(Form1.lojaAtual.Recordset!incidencia), 0, Form1.lojaAtual.Recordset!incidencia)
        nTipo = IIf(IsNull(Form1.lojaAtual.Recordset!TIPO), 0, Form1.lojaAtual.Recordset!TIPO)
    
        .data5.Recordset.MoveFirst
        While Not .data5.Recordset.EOF
            vResposta = False
            vTentativas = 0
            If .data5.Recordset!Destino = "A Receber & Crediario" Then
                DoEvents
                If Efetiva_Crediario(CDbl(nIncidencia), CDbl(nJuros), CStr(nTipo), cControleCX) = False Then
                    TerminaConexao True
                    Fecha_Venda_Orcamento = False
                    Exit Function
                End If
            ElseIf .data5.Recordset!Destino = "Cartao de Credito" Then
                DoEvents
                If Efetiva_Cartao(cControleCX) = False Then
                    TerminaConexao True
                    Fecha_Venda_Orcamento = False
                    Exit Function
                End If
            ElseIf .data5.Recordset!Destino = "Cheques Recebidos" Then
                DoEvents
                If Efetiva_Cheque(cControleCX) = False Then
                    TerminaConexao True
                    Fecha_Venda_Orcamento = False
                    Exit Function
                End If
            ElseIf .data5.Recordset!Destino = "Caixa" Then
                DoEvents
                If Efetiva_Dinheiro(cControleCX) = False Then
                    TerminaConexao True
                    Fecha_Venda_Orcamento = False
                    Exit Function
                End If
            End If
             If Not .data5.Recordset.EOF Then
               .data5.Recordset.MoveNext
             End If
         Wend
 
    End If
    .dbcombo1 = IIf(IsNull(.datPrimaryrs.Recordset!cliente) Or Len(Trim(.datPrimaryrs.Recordset!cliente)) <= 0, "", .datPrimaryrs.Recordset!cliente)
End With

    Fecha_Venda_Orcamento = True

Exit Function
Erro:
MsgBox "Erro ao efetivar formas de pagamento." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
Fecha_Venda_Orcamento = False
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
    .data5.Recordset!Codigo = .txtFields(0).Text
    .data5.Recordset!codforma = ""
    .data5.Recordset!GRUPOFORMA = "Troca"
    .data5.Recordset!forma = ""
    .data5.Recordset!datafat = Date
    .data5.Recordset!valor = 0
    .data5.Recordset!dias = 0
    .data5.Recordset.Update
    .datPrimaryrs.Recordset!valor = 0
    .datPrimaryrs.Recordset!totalbruto = 0
End With

Efetiva_Troca_Rapida = True

Exit Function
Erro:
MsgBox "Erro ao criar parcelas de troca." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
Efetiva_Troca_Rapida = False
End Function



Public Sub Cancela_Recebimento()
On Error GoTo Erro

With Orcamento
    'Limpa Caixa
    .data6.RecordSource = "select * from caixa where CODIGOORC='" & .datPrimaryrs.Recordset!Codigo & "'"
    .data6.Refresh
    If .data6.Recordset.RecordCount > 0 Then
        .data6.Recordset.MoveFirst
        While Not .data6.Recordset.EOF
            .data6.Recordset.Delete
            .data6.Recordset.MoveFirst
        Wend
    End If
    'Limpa AReceber
    .DATA8.RecordSource = "select * from ARECEBER where TITULO='" & .datPrimaryrs.Recordset!Codigo & "'"
    .DATA8.Refresh
    If .DATA8.Recordset.RecordCount > 0 Then
        While Not .DATA8.Recordset.EOF
            .DATA8.Recordset.Delete
            .DATA8.Recordset.MoveFirst
        Wend
    End If
    'Limpa vendascartao
    .DadosCartao.RecordSource = "select * from vendascartao where doc='" & .datPrimaryrs.Recordset!Codigo & "'"
    .DadosCartao.Refresh
    If .DadosCartao.Recordset.RecordCount > 0 Then
        While Not .DadosCartao.Recordset.EOF
            .DadosCartao.Recordset.Delete
            .DadosCartao.Recordset.MoveFirst
        Wend
    End If
    'Limpa cheques
    .cheques.RecordSource = "Select * from cheques where numero='" & .datPrimaryrs.Recordset!Codigo & "'"
    .cheques.Refresh
    If .cheques.Recordset.RecordCount > 0 Then
        While Not .cheques.Recordset.EOF
            .cheques.Recordset.Delete
            .cheques.Recordset.MoveFirst
        Wend
    End If
    .datPrimaryrs.Recordset!recebido = ""
    .datPrimaryrs.Recordset!feito = "N"
    .datPrimaryrs.Recordset.Update
End With

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Public Function Efetiva_Itens_Orcamento() As Boolean
On Error GoTo Erro
    Dim nLiquido As Currency
    Dim nCusto As Currency
    
    With Orcamento
        nValorDesconto = 0
        nPercDesconto = 0
        If Len(Trim(.DescNota)) > 0 Then
           If IsNumeric(.DescNota) Then
              nValorDesconto = CCur(IIf(IsNull(.DescNota) Or Len(Trim(.DescNota)) <= 0, 0, .DescNota))
              nPercDesconto = CCur(IIf(IsNull(.Perdescnota) Or Len(Trim(.Perdescnota)) <= 0, 0, .Perdescnota))
           Else
              nValorDesconto = 0
              nPercDesconto = 0
           End If
        End If
        
        If .Data1.Recordset.RecordCount > 0 Then
            .Data1.Recordset.MoveFirst
            While Not .Data1.Recordset.EOF
                If .itensadevolver.Recordset.RecordCount > 0 Then
                    nLiquido = Round(Val(.totalmov) / Val(.Data1.Recordset.RecordCount), 2)
                    nCusto = .Data1.Recordset!CUSTO * .Data1.Recordset!quantidade
                Else
                    If nPercDesconto = 0 Then
                       nLiquido = .Data1.Recordset!Total
                    Else
                       nLiquido = .Data1.Recordset!Total - (.Data1.Recordset!Total * nPercDesconto) / 100
                    End If
                    nCusto = .Data1.Recordset!CUSTO * .Data1.Recordset!quantidade
                End If
                If Not Atendimento_AtualizaLiquido_Custo_Itensorc(.Data1.Recordset!IDUNICO, nLiquido, nCusto, .txtFields(0)) Then
                    Exit Function
                End If
                .Data1.Recordset.MoveNext
            Wend
        End If
    End With
    
    Efetiva_Itens_Orcamento = True
    
Exit Function

Erro:
MsgBox "Erro ao efetivar os ítens da venda." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
Efetiva_Itens_Orcamento = False
Resume Next
End Function



