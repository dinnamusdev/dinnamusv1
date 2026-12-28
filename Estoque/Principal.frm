VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form Form1 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "DinnamuS - Automação"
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Palette         =   "Principal.frx":1E5A
   ScaleHeight     =   540
   ScaleWidth      =   11595
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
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
   Begin MSAdodcLib.Adodc camposnovos 
      Height          =   330
      Left            =   240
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
      Visible         =   0   'False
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
      Visible         =   0   'False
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
      Visible         =   0   'False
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
      Visible         =   0   'False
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
Public vFormulario  As String
Public mensagem_usuario As String
Public aberto As Boolean

Public Sub Ajusta_Tela()
    Me.Top = 0
    Me.Left = 0
    Me.Width = Screen.Width
    Barra_Topo.Left = Barra_Logo.Width
    Barra_Topo.Width = Me.Width - Barra_Logo.Width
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
            CODCAIXA = vArr(2)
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
            vFormulario = vArr(14)
            CodVendaCaixa = vArr(15)
            
            If vTipoUsuario = "Gerente" Or vTipoUsuario = "Caixa" Or vTipoUsuario = "Caixa_Liberado" Then
                UsuarioCaixa = True
                CodUsuarioCaixa = Val(CodOperadorCaixa)
                CodUsuarioCaixaVenda = Val(CodVendaCaixa)
            End If

        Else
            MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Estoque"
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

Private Sub Form_Activate()
On Error GoTo skdfkj
    Ajusta_Tela
    lbNomeUsuario.Caption = vNomeUsuario
    lbNomeLoja.Caption = vNomeLoja
    
    Form1.lojaAtual.RecordSource = "select * from lojas where codigo=" & vCodigoLoja
    Form1.lojaAtual.Refresh
    
    
    
    If Len(Trim(vFormulario)) > 0 And aberto = False Then
        aberto = True
        If vFormulario = "CadastroProdutos" Then
            CadastroProdutos.Show
            
        ElseIf vFormulario = "Pedido" Then
                PedidoRegistrar.tipodocumento = "Pedido"
                PedidoRegistrar.Show 1
            End
        ElseIf vFormulario = "FrmRev" Then
                frmREV.Show 1
            End
        ElseIf vFormulario = "Registrar Compra" Then
                PedidoRegistrar.tipodocumento = "Registrar Compra"
                PedidoRegistrar.Show 1
            End
        ElseIf vFormulario = "MovProdEst" Then
            MovProdEst.Show 1
            End
        ElseIf vFormulario = "ConsultarEstoque" Then
            ConsultarEstoque.Show
            
        ElseIf vFormulario = "cadgrupos" Then
            cadgrupos.Show 1
            End
            
       ElseIf vFormulario = "frmCadastroProdutoBasico" Then
            frmCadastroProdutoBasico.Show 1
            End
        ElseIf vFormulario Like "frmIntegracaoNFE*" Then
            
            Dim vrDados As Variant
            vrDados = Split(vFormulario, ":")
            If UBound(vrDados) > 0 Then
                frmIntegracaoNFE.nIDMov_SPED = vrDados(1)
            End If
            
            frmIntegracaoNFE.Show
            
        ElseIf vFormulario = "frmMobileGerarSinc" Then
            frmMobileGerarSinc.Show 1
            End
        ElseIf vFormulario = "cadgrades" Then
            cadgrades.Show 1
            End
        ElseIf vFormulario = "CadastrodeCores" Then
            ConsultaCores.Show 1
            End
        ElseIf vFormulario = "FrmCalculoPrecos" Then
            frmCalculoPrecos.Show 1
            End
        ElseIf vFormulario = "frmPagamentoFrete" Then
            frmPagamentoFrete.Show 1
            End
        ElseIf vFormulario = "MudarPreco" Then
            MudarPreco.Show 1
            End
        ElseIf vFormulario = "ManutencaoLotes" Then
            ManutencaoLotes.Show 1
            End
        ElseIf vFormulario = "cadtabpreco" Then
            cadtabpreco.Show 1
            End
        ElseIf vFormulario = "ReajustePreco" Then
            ReajustePreco.Show 1
            End
        ElseIf vFormulario = "Consultaregistrar" Then
            Consultaregistrar.Show 1
            End
        ElseIf vFormulario = "frmRelatorioNaoContados" Then
            frmRelatorioNaoContados.Show 1
            End
        
        ElseIf vFormulario = "frmGerenciarPDV" Then
            frmPDVGerenciar.Show 1
            End
        ElseIf vFormulario = "frmPDV_Notif" Then
            frmPDV_Notif.Show 1
            End
        ElseIf vFormulario = "TipoMovEstoque" Then
            TipoMovEstoque.Show 1
            End
        ElseIf vFormulario = "etiqueta" Then
            etiqueta.Show 1
            End
        ElseIf vFormulario = "Inventario" Then
            Inventario.Show 1
            End
        ElseIf vFormulario = "ExportaInventario" Then
            ExportaInventario.Show 1
            End
        ElseIf vFormulario = "LerInventario" Then
            LerInventario.Show 1
            End
        ElseIf vFormulario = "zerarestoque" Then
            zerarestoque.Show 1
            End
        ElseIf vFormulario = "MudarDesconto" Then
            MudarDesconto.Show 1
            End
        ElseIf vFormulario = "RelTabelaDepreco" Then
            RelTabelaDepreco.Show 1
            End
        ElseIf vFormulario = "GerarPLU" Then
            GerarPLU.Show 1
            End
        ElseIf vFormulario = "MOVIESTOQUE" Then
                RelPosEst.tipo = "MOVIESTOQUE"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "POSESTOQUE" Then
                RelPosEst.tipo = "POSESTOQUE"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "PLANILHA_COLETAGEM" Then
                RelPosEst.tipo = "PLANILHA_COLETAGEM"
                RelPosEst.Show 1
            End
            
        ElseIf vFormulario = "ENTRADASAIDA" Then
                RelPosEst.tipo = "ENTRADASAIDA"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "TRANSFERENCIAS" Then
                RelPosEst.tipo = "TRANSFERENCIAS"
                RelPosEst.Show 1
            End
         ElseIf vFormulario = "TRANSF_POR_PRODUTO" Then
                RelPosEst.tipo = "TRANSF_POR_PRODUTO"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "SEMMOVIMENTO" Then
                RelPosEst.tipo = "SEMMOVIMENTO"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "Vemdas_Geral" Then
                RelPosEst.tipo = "Vemdas_Geral"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "SEMTRANSFERENCIA" Then
                RelPosEst.tipo = "SEMTRANSFERENCIA"
                RelPosEst.Show 1
            End
            
        ElseIf vFormulario = "MuiltiFilial_saldoestoque" Then
                RelPosEst.tipo = "MuiltiFilial_saldoestoque"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "ESTOQUEPORFILIALSAI" Then
                RelPosEst.tipo = "ESTOQUEPORFILIALSAI"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "ESTOQUEPORFILIALENT" Then
                RelPosEst.tipo = "ESTOQUEPORFILIALENT"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "SEMCOMPRA" Then
                RelPosEst.tipo = "SEMCOMPRA"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "Vemdas_Fornecedor" Then
                RelPosEst.tipo = "Vemdas_Fornecedor"
                RelPosEst.Show 1
            End
        ElseIf vFormulario = "ReqMercadorias" Then
            ReqMercadorias.Show 1
            End
        ElseIf vFormulario = "frmRequisicaoMercadoria" Then
            frmRequisicaoMercadoria.Show 1
            End

        Else
            MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Estoque"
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
On Error GoTo kjkfjdk

cUsuario = frmControle.data1.Recordset!sigla
Permissoes.Recordset.MoveFirst
Permissoes.Recordset.Find ("codusuario='" & cUsuario & "' and codmodulo='" & nIndice & "'")
If Not Permissoes.Recordset.EOF Then
   VerPermissao = 1
Else
   MsgBox "Usuário não tem permissão de acesso a este modulo", vbInformation
   VerPermissao = 0
End If

Exit Function

kjkfjdk:
MsgBox Err.Description

End Function
