VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn2.ocx"
Begin VB.Form frmMenuFinc 
   Appearance      =   0  'Flat
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   8775
   ClientLeft      =   7200
   ClientTop       =   2190
   ClientWidth     =   4815
   ControlBox      =   0   'False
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
   Icon            =   "frmMenuFin.frx":0000
   LinkTopic       =   "frmControle"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8775
   ScaleWidth      =   4815
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame frMenu 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   4815
      Begin DevPowerFlatBttn.FlatBttn fltPagar 
         Height          =   645
         Left            =   1500
         TabIndex        =   1
         Top             =   0
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   1138
         BorderStyle     =   0
         Caption         =   ""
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuFin.frx":1CFA
         PictureOver     =   "frmMenuFin.frx":2180
      End
      Begin DevPowerFlatBttn.FlatBttn fltCheques 
         Height          =   645
         Left            =   1500
         TabIndex        =   2
         Top             =   645
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   1138
         BorderStyle     =   0
         Caption         =   ""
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuFin.frx":2606
         PictureOver     =   "frmMenuFin.frx":2B4F
         PictureDisabled =   "frmMenuFin.frx":3098
      End
      Begin DevPowerFlatBttn.FlatBttn fltCartao 
         Height          =   645
         Left            =   1500
         TabIndex        =   3
         Top             =   1290
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   1138
         BorderStyle     =   0
         Caption         =   ""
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuFin.frx":35E1
         PictureOver     =   "frmMenuFin.frx":3AE8
      End
      Begin DevPowerFlatBttn.FlatBttn fltABC 
         Height          =   645
         Left            =   1500
         TabIndex        =   4
         Top             =   1935
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   1138
         BorderStyle     =   0
         Caption         =   ""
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmMenuFin.frx":3FEF
         PictureOver     =   "frmMenuFin.frx":4427
      End
      Begin VB.Image imgCadastro 
         Height          =   5550
         Left            =   480
         Picture         =   "frmMenuFin.frx":485F
         Stretch         =   -1  'True
         Top             =   3000
         Width           =   4215
      End
   End
   Begin VB.Menu gerencial 
      Caption         =   "&Gerencial"
      Index           =   1
      Begin VB.Menu abcVendas 
         Caption         =   "Curva ABC de Vendas"
         Index           =   2
         Shortcut        =   ^A
      End
      Begin VB.Menu analisevendasdd 
         Caption         =   "Resumo de &Vendas"
         Index           =   3
      End
      Begin VB.Menu resumodeformadepagamento 
         Caption         =   "Resumo de &Formas de Pagamentos"
         Index           =   4
      End
      Begin VB.Menu setgf 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu reldetalhes 
         Caption         =   "&Relatorio de &Detalhes da Venda"
         Index           =   6
      End
      Begin VB.Menu markup 
         Caption         =   "&Mark - UP de Vendas"
         Index           =   7
      End
      Begin VB.Menu relcomissao 
         Caption         =   "Relatorio de Comissão"
      End
      Begin VB.Menu ProcessosAdicionais 
         Caption         =   "Relatorios Adicionais"
         Begin VB.Menu comissaoPorFAixa 
            Caption         =   "Relatorio de Comissão Por Faixa"
         End
      End
      Begin VB.Menu relotorioVenda 
         Caption         =   "Relatorio de Venda (Definitiva/Condicional)"
      End
      Begin VB.Menu seta222 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu auditoriaa 
         Caption         =   "&Auditoria"
         Index           =   9
      End
      Begin VB.Menu vendasporcliente 
         Caption         =   "Vendas Por C&liente"
         Index           =   10
      End
   End
   Begin VB.Menu Financeiro 
      Caption         =   "&Financeiro"
      Index           =   11
      Begin VB.Menu chquesre 
         Caption         =   "Cheques Recebidos"
         Index           =   12
         Shortcut        =   ^H
      End
      Begin VB.Menu chequesemitidos 
         Caption         =   "Cheques &Emitidos"
         Index           =   13
      End
      Begin VB.Menu tabsibc 
         Caption         =   "Tabela de Situações &Bancarias"
         Index           =   14
      End
      Begin VB.Menu setas 
         Caption         =   "-"
         Index           =   15
      End
      Begin VB.Menu cartaocredito 
         Caption         =   "&Cartão de Credito"
         Index           =   16
         Shortcut        =   ^C
      End
      Begin VB.Menu seta123 
         Caption         =   "-"
         Index           =   17
      End
      Begin VB.Menu aniver 
         Caption         =   "Carta de &Aniversário"
         Index           =   18
      End
      Begin VB.Menu etiqcarta 
         Caption         =   "E&tiqueta da Carta de Aniversário"
         Index           =   19
      End
      Begin VB.Menu SETA009383 
         Caption         =   "-"
         Index           =   20
      End
      Begin VB.Menu RELRESUMOARECEBER 
         Caption         =   "Relatorio do Contas a Receber"
         Index           =   23
      End
      Begin VB.Menu set996 
         Caption         =   "-"
         Index           =   25
      End
      Begin VB.Menu contaspagar 
         Caption         =   "Contas a &Pagar"
         Index           =   26
         Shortcut        =   ^P
      End
      Begin VB.Menu relapagaranalitico 
         Caption         =   "Relatorio Contas a Pagar"
         Index           =   27
      End
      Begin VB.Menu agendafinanceira 
         Caption         =   "Agenda Financeira"
      End
      Begin VB.Menu agendacheque 
         Caption         =   "Agenda de Financeira - Cheques"
      End
      Begin VB.Menu CentroDeCusto 
         Caption         =   "Centro de Custo"
      End
      Begin VB.Menu permissaoCentro 
         Caption         =   "Permissão do Centro de Custo"
      End
   End
   Begin VB.Menu cobranca 
      Caption         =   "Co&brança"
      Index           =   29
      Begin VB.Menu bloqcli 
         Caption         =   "Blo&queio de Clientes em Debito"
         Index           =   30
      End
      Begin VB.Menu desbloq 
         Caption         =   "&Desbloqueio de Devedores"
         Index           =   31
      End
      Begin VB.Menu resultadoultbloq 
         Caption         =   "Resultado do &Ultimo Bloqueio"
         Index           =   32
      End
      Begin VB.Menu seta44 
         Caption         =   "-"
         Index           =   33
      End
      Begin VB.Menu avisocob 
         Caption         =   "&Aviso de Cobrança"
         Index           =   34
      End
      Begin VB.Menu SETA5677 
         Caption         =   "-"
         Index           =   35
      End
      Begin VB.Menu avisoRegistrospc 
         Caption         =   "A&viso de Registro SPC"
         Index           =   36
      End
      Begin VB.Menu setadds 
         Caption         =   "-"
         Index           =   37
      End
      Begin VB.Menu spc 
         Caption         =   "&Registro &SPC"
         Index           =   38
      End
   End
   Begin VB.Menu Sair 
      Caption         =   "&SAIR"
      Index           =   39
   End
End
Attribute VB_Name = "frmMenuFinc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub AjustaTela()
On Error GoTo Erro

        frmMenuFinc.Top = Form1.Height
        frmMenuFinc.Left = Menu.fmOpcoes.Left
        frmMenuFinc.Height = Menu.fmOpcoes.Height
        frmMenuFinc.Width = Form1.Width - Menu.Logo_Fundo.Width
        frMenu.Height = Me.Height - 200
        frMenu.Left = Me.Width - frMenu.Width
        imgCadastro.Top = frMenu.Height - imgCadastro.Height - 150
        imgCadastro.Left = frMenu.Width - imgCadastro.Width
        fltPagar.Top = frMenu.Height / 50
        fltCheques.Top = fltPagar.Top + fltPagar.Height
        fltCartao.Top = fltCheques.Top + fltCheques.Height
        fltABC.Top = fltCartao.Top + fltCartao.Height
        If fltABC.Top + fltABC.Height > imgCadastro.Top Then
            imgCadastro.Height = imgCadastro.Height - ((fltABC.Top + fltABC.Height) - imgCadastro.Top)
            imgCadastro.Width = imgCadastro.Width - ((fltABC.Top + fltABC.Height) - imgCadastro.Top)
            imgCadastro.Top = frMenu.Height - imgCadastro.Height - 150
            imgCadastro.Left = frMenu.Width - imgCadastro.Width
        End If

Exit Sub
Erro:
MsgBox "Erro ao redimencionar tela." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub agendacheque_Click()
On Error GoTo jdaskjdk
        
        frmConsultaFinanceiraCheque.Show 1

Exit Sub
jdaskjdk:
MsgBox Err.Description
        
End Sub

Private Sub agendafinanceira_Click()
On Error GoTo jdaskjdk

        frmConsultaFinanceira.Show 1
Exit Sub
jdaskjdk:
MsgBox Err.Description


End Sub

Private Sub CentroDeCusto_Click()
    Abre_Modulo_Financeiro ("apagar_CentroDeCusto")
End Sub

Private Sub comissaoPorFAixa_Click()
On Error GoTo skdskd

Abre_Modulo_Venda ("frmComissaoPorFaixa")


Exit Sub
skdskd:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
        AjustaTela
End Sub
Private Sub Form_Resize()
        AjustaTela
End Sub

Private Sub fltABC_Click()
On Error GoTo Erro
    Abre_Modulo_Financeiro ("RelCurvaABC")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub fltCartao_Click()
On Error GoTo Erro
    Abre_Modulo_Financeiro ("VendasCartao")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub fltCheques_Click()
On Error GoTo Erro
    Abre_Modulo_Financeiro ("Cadastrocheques")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub fltPagar_Click()
On Error GoTo Erro
    Abre_Modulo_Financeiro ("apagar")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub abcVendas_Click(Index As Integer)
On Error GoTo Erro
    fltABC_Click
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub analisevendasdd_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("RelVendasAnalise")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub aniver_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("ANIVERSARIO")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub areceber_Click(Index As Integer)
On Error GoTo Erro
  Abre_Modulo_Financeiro ("ctareceber")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub auditoriaa_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("ConsultarAuditoria")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub avisocob_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("AvisoCobranca")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub avisoRegistrospc_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("AvisoRegistro")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub baixarapida_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("PagarDoc")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub bloqcli_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("Bloqueio")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub cartaocredito_Click(Index As Integer)
On Error GoTo Erro
    fltCartao_Click
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub chequesemitidos_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("CadchequesEmi")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub chquesre_Click(Index As Integer)
On Error GoTo Erro
    fltCheques_Click
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub contaspagar_Click(Index As Integer)
On Error GoTo Erro
    fltPagar_Click
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub desbloq_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("Desbloquear")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub etiqcarta_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("EtiquetaCliente")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub markup_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("RelMarkUP")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub relapagaforn_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("Relatorioapagar2")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub permissaoCentro_Click()
    Abre_Modulo_Financeiro ("apagar_ControlePermissao")
End Sub

Private Sub relapagaranalitico_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("Relatorioapagar")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub relclientesk_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("RelatorioReceber2")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub relcomissao_Click()

On Error GoTo Erro
    Abre_Modulo_Financeiro ("RelComissao")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next

End Sub

Private Sub reldetalhes_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("DetalhesdasVendas")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub relotorioVenda_Click()
On Error GoTo Erro
    Abre_Modulo_Financeiro ("RelVendaDefCond")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next

End Sub

Private Sub RELRESUMOARECEBER_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("Relatorioreceber")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub resultadoultbloq_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("ResultadoBloq")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub resumodeformadepagamento_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("ResumoFormaPagamento")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Sair_Click(Index As Integer)
Unload Me
End Sub

Private Sub spc_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("RegistroSPC")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub tabsibc_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("TabelaSituCh")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub vendasporcliente_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Financeiro ("RelVendaCliente")
Exit Sub
Erro:
MsgBox "Erro ao Executar Comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub
