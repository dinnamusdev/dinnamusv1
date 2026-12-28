VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn2.ocx"
Begin VB.Form frmMenuFilial 
   Appearance      =   0  'Flat
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   8775
   ClientLeft      =   7200
   ClientTop       =   2190
   ClientWidth     =   4815
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   FillColor       =   &H0045C0EF&
   FillStyle       =   0  'Solid
   Icon            =   "frmMenuFilial.frx":0000
   LinkTopic       =   "Form1"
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
      Begin DevPowerFlatBttn.FlatBttn fltCaixa 
         Height          =   645
         Left            =   1500
         TabIndex        =   1
         Top             =   120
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
         Picture         =   "frmMenuFilial.frx":1CFA
         PictureOver     =   "frmMenuFilial.frx":2120
      End
      Begin DevPowerFlatBttn.FlatBttn fltCotacoes 
         Height          =   645
         Left            =   1500
         TabIndex        =   2
         Top             =   765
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
         Picture         =   "frmMenuFilial.frx":2546
         PictureOver     =   "frmMenuFilial.frx":2D92
      End
      Begin DevPowerFlatBttn.FlatBttn fltOrcamentos 
         Height          =   645
         Left            =   1500
         TabIndex        =   3
         Top             =   1410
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
         Picture         =   "frmMenuFilial.frx":3203
         PictureOver     =   "frmMenuFilial.frx":367A
      End
      Begin DevPowerFlatBttn.FlatBttn fltVendas 
         Height          =   645
         Left            =   1500
         TabIndex        =   4
         Top             =   2040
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
         Picture         =   "frmMenuFilial.frx":3AF1
         PictureOver     =   "frmMenuFilial.frx":3E85
      End
      Begin DevPowerFlatBttn.FlatBttn fltEnvia 
         Height          =   645
         Left            =   1500
         TabIndex        =   5
         Top             =   2745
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
         Picture         =   "frmMenuFilial.frx":4219
         PictureOver     =   "frmMenuFilial.frx":4668
      End
      Begin DevPowerFlatBttn.FlatBttn fltRecebe 
         Height          =   645
         Left            =   1500
         TabIndex        =   6
         Top             =   3495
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
         Picture         =   "frmMenuFilial.frx":4AB7
         PictureOver     =   "frmMenuFilial.frx":4F4B
      End
      Begin VB.Image imgCadastro 
         Height          =   4395
         Left            =   645
         Picture         =   "frmMenuFilial.frx":53DF
         Stretch         =   -1  'True
         Top             =   4200
         Width           =   3690
      End
   End
   Begin MSAdodcLib.Adodc abrir 
      Height          =   360
      Left            =   960
      Top             =   3480
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from abrircaixa where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Menu Vend 
      Caption         =   "Módulo de &Vendas"
      Index           =   1
      Begin VB.Menu Cotacoes 
         Caption         =   "Cotações"
         Index           =   2
         Shortcut        =   ^C
      End
      Begin VB.Menu Orcamentos 
         Caption         =   "Orçamentos"
         Index           =   3
         Shortcut        =   ^O
      End
      Begin VB.Menu Vendas 
         Caption         =   "Vendas"
         Index           =   4
         Shortcut        =   ^V
      End
      Begin VB.Menu mnCheckOut 
         Caption         =   "Check-Out"
         Index           =   29
         Shortcut        =   ^K
      End
      Begin VB.Menu ConsultaNotasEmEdicao 
         Caption         =   "Consultar Notas em Edição"
         Index           =   199
      End
      Begin VB.Menu TrocarOp 
         Caption         =   "Trocar Operador de Caixa"
      End
      Begin VB.Menu fatvenda 
         Caption         =   "Faturar Vendas"
      End
      Begin VB.Menu setorEntrega 
         Caption         =   "Setor de Entrega"
         Begin VB.Menu entrega 
            Caption         =   "Entrega de mercadoria"
         End
         Begin VB.Menu relatorioEntrega 
            Caption         =   "Relatório"
         End
      End
      Begin VB.Menu DefinirHostGerencial 
         Caption         =   "Definir/Remover Host Gerencial"
         Index           =   101
      End
      Begin VB.Menu ResumoCotacoes 
         Caption         =   "Resumo de Cotações"
      End
      Begin VB.Menu dv1 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu orcUnificados 
         Caption         =   "Orçamentos &Unificados"
         Index           =   6
      End
      Begin VB.Menu dv2 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu Debitos 
         Caption         =   "Lançar &Débitos"
         Index           =   8
      End
      Begin VB.Menu orcRecebidos 
         Caption         =   "&Orçamentos Recebidos"
         Index           =   9
      End
      Begin VB.Menu reajPreco 
         Caption         =   "Co&tações Canceladas"
         Index           =   10
      End
      Begin VB.Menu dv3 
         Caption         =   "-"
         Index           =   11
      End
      Begin VB.Menu mnAbrirCaixa 
         Caption         =   "&Abrir Caixa"
         Index           =   12
         Shortcut        =   ^A
      End
      Begin VB.Menu ControleCaixa 
         Caption         =   "Controle de Ca&ixa"
         Index           =   13
      End
      Begin VB.Menu ResCaixa 
         Caption         =   "&Resumo do Caixa"
         Index           =   14
      End
      Begin VB.Menu ResumoGeral 
         Caption         =   "Resumo &Geral do Caixa"
         Index           =   39
      End
      Begin VB.Menu EncerraCaixa 
         Caption         =   "&Encerra ECF/Caixa"
         Index           =   15
      End
      Begin VB.Menu dv4 
         Caption         =   "-"
         Index           =   16
      End
      Begin VB.Menu consPrecos 
         Caption         =   "Con&sulta de Preços"
         Index           =   17
      End
      Begin VB.Menu dv5 
         Caption         =   "-"
         Index           =   17
      End
      Begin VB.Menu CancelarCupom 
         Caption         =   "Cancelar Cupom &Fiscal"
         Index           =   18
      End
      Begin VB.Menu X 
         Caption         =   "Leitura &X"
         Index           =   19
      End
      Begin VB.Menu Z 
         Caption         =   "Redução &Z"
         Index           =   20
      End
      Begin VB.Menu MemoriaECF 
         Caption         =   "&Memória Fiscal"
         Index           =   22
      End
      Begin VB.Menu Notafiscal1a 
         Caption         =   "Nota Fiscal 1a"
      End
      Begin VB.Menu funcoesAd 
         Caption         =   "Funções Adicionais"
         Begin VB.Menu manutencaoVendedor 
            Caption         =   "Manutenção de Comissão de Vendedor"
         End
      End
      Begin VB.Menu cartaofidelidade 
         Caption         =   "Cartão Fidelidade"
         Begin VB.Menu cartaofidelidade_filial 
            Caption         =   "Envia/Receber Cartão Fidelidade - Filial"
         End
         Begin VB.Menu cartaofidelidadematriz 
            Caption         =   "Envia/Receber Cartão Fidelidade - Matriz"
         End
      End
   End
   Begin VB.Menu Serv 
      Caption         =   "Módulo de Se&rviços"
      Index           =   23
      Begin VB.Menu os 
         Caption         =   "Ordem de Serviço"
      End
      Begin VB.Menu cadastroservico 
         Caption         =   "Cadastro de Serviço"
      End
      Begin VB.Menu cadrespservico 
         Caption         =   "Cadastro Resp. Serv."
      End
      Begin VB.Menu tabeladecomissaoProdutoGrupo 
         Caption         =   "Tabela de Comissão Produto(Grupo)"
      End
      Begin VB.Menu tabelacomissaoservico 
         Caption         =   "Tabela de Comissão Serviço(Grupo)"
      End
      Begin VB.Menu relcomissao 
         Caption         =   "Relatório de Comissão (OS)"
      End
      Begin VB.Menu objetoServico 
         Caption         =   "Objeto do Serviço"
      End
   End
   Begin VB.Menu Sair 
      Caption         =   "&SAIR"
      Index           =   28
   End
End
Attribute VB_Name = "frmMenuFilial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim vRetorno As Boolean

Public Function LocalizaJanelasAbertas() As Boolean
On Error GoTo Erro
    LocalizaJanelasAbertas = False

    If LocalizaJanela("Caixa DinnamuS") = True Then
        LocalizaJanelasAbertas = True
        Exit Function
    '-ElseIf LocalizaJanela("Vendas DinnamuS") = True Then
     '   LocalizaJanelasAbertas = True
      '  Exit Function
    ElseIf LocalizaJanela("Check-Out DinnamuS") = True Then
        LocalizaJanelasAbertas = True
        Exit Function
    ElseIf LocalizaJanela("Cancelamento de Cupom Fiscal") = True Then
        LocalizaJanelasAbertas = True
        Exit Function
    ElseIf LocalizaJanela("Leitura X") = True Then
        LocalizaJanelasAbertas = True
        Exit Function
    ElseIf LocalizaJanela("Redução Z") = True Then
        LocalizaJanelasAbertas = True
        Exit Function
    ElseIf LocalizaJanela("Encerramento de Caixa") = True Then
        LocalizaJanelasAbertas = True
        Exit Function
    ElseIf LocalizaJanela("Cadastro de Caixas") = True Then
        LocalizaJanelasAbertas = True
        Exit Function
    End If

Exit Function
Erro:
MsgBox "Erro ao verificar Instâncias Abertas." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
LocalizaJanelasAbertas = False
End Function


Public Sub AjustaTela()
On Error GoTo Erro

        frmMenuVendas.Top = Form1.Height
        frmMenuVendas.Left = Menu.fmOpcoes.Left
        frmMenuVendas.Height = Menu.fmOpcoes.Height
        frmMenuVendas.Width = Form1.Width - Menu.Logo_Fundo.Width
        frMenu.Height = Me.Height - 200
        frMenu.Left = Me.Width - frMenu.Width
        imgCadastro.Top = frMenu.Height - imgCadastro.Height
        imgCadastro.Left = frMenu.Width - imgCadastro.Width
        fltCaixa.Top = frMenu.Height / 30
        fltCotacoes.Top = fltCaixa.Top + fltCaixa.Height
        fltOrcamentos.Top = fltCotacoes.Top + fltCotacoes.Height
        fltVendas.Top = fltOrcamentos.Top + fltOrcamentos.Height
        If fltVendas.Top + fltVendas.Height > imgCadastro.Top Then
            imgCadastro.Height = imgCadastro.Height - ((fltVendas.Top + fltVendas.Height) - imgCadastro.Top)
            imgCadastro.Width = imgCadastro.Width - ((fltVendas.Top + fltVendas.Height) - imgCadastro.Top)
            imgCadastro.Top = frMenu.Height - imgCadastro.Height - 150
            imgCadastro.Left = frMenu.Width - imgCadastro.Width
        End If
Exit Sub
Erro:
MsgBox "Erro ao redimencionar tela." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub



Private Sub cadastroservico_Click()
  
        If Form1.Verivica_Status_Caixa(Form1.CODCAIXA, Form1.LojaAtual.Recordset!codigo, "Unificado") = True Then
            Abre_Modulo_Venda ("FrmServicos")
        Else
            nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
        End If
   

End Sub

Private Sub cadrespservico_Click()
 
    Abre_Modulo_Venda ("CadRespServ")

End Sub

Private Sub cartaofidelidade_filial_Click()
    Abre_Modulo_Venda ("SincronizarCartaoFidelidade")

End Sub

Private Sub cartaofidelidadematriz_Click()
        Abre_Modulo_Venda ("SincronizarCartaoFidelidadeMatriz")
End Sub

Private Sub ConsultaNotasEmEdicao_Click(Index As Integer)
Abre_Modulo_Venda ("frmNotasEmEdicao")
End Sub

Private Sub DefinirHostGerencial_Click(Index As Integer)
On Error GoTo fkdjfkj
Dim cTipoOp As String
If VerificarParametrosHostGerencial_Dinnamus() Then
   cTipoOp = "Remoção"
Else
   cTipoOp = "Definição"
End If


If VerificaAcesso("DefinirHostGer", , , cTipoOp & " de Host Gerencial") = 1 Then
   If MsgBox("Confirma a " & cTipoOp & " micro como Host Gerencial ?", vbInformation + vbYesNo) = vbYes Then
        If DefinirHostGerencial_Dinnamus(cTipoOp) Then
           MsgBox "Operação realizada com sucesso", vbInformation
        Else
           MsgBox "Não foi possível definir Host Gerencial ", vbExclamation
        End If
   End If
Else
    MsgBox "Usuário não possui permissão para executar esta operação", vbExclamation
End If




Exit Sub
fkdjfkj:
MsgBox Err.Description
End Sub
Public Function VerificarParametrosHostGerencial_Dinnamus() As Boolean
On Error GoTo skdjskdjk

Dim cChaveHostGerencial As String
cChaveHostGerencial = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "HostGerencial")
If Len(Trim(cChaveHostGerencial)) > 0 Then
   VerificarParametrosHostGerencial_Dinnamus = True
End If

Exit Function
skdjskdjk:
MsgBox Err.Description


End Function
Public Function DefinirHostGerencial_Dinnamus(cTipoOp As String) As Boolean
On Error GoTo skdjskdjk

Dim cStringValidacao As String
Dim cNomeMicro As String
cNomeMicro = cGetComputerName

cStringValidacao = Base64Encode(Left(cNomeMicro, Len(cNomeMicro) - 1))
If cTipoOp = "Definição" Then
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "HostGerencial", cStringValidacao
Else
    DeleteValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "HostGerencial"
End If
DefinirHostGerencial_Dinnamus = True

Exit Function
skdjskdjk:
MsgBox Err.Description


End Function
Private Sub entrega_Click()
        Abre_Modulo_Venda ("frmEntregaVenda")
End Sub

Private Sub fatvenda_Click()
    Abre_Modulo_Venda ("frmFaturarNotas")
End Sub

Private Sub Form_Activate()
        AjustaTela
End Sub
Private Sub Form_Resize()
        AjustaTela
End Sub

Private Sub fltCaixa_Click()
On Error GoTo Erro
    
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If
    vRetorno = False
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer Abertura de Caixa", 5, "Acesso Negado", "")
        Exit Sub
    Else
        Abre_Modulo_Venda ("abrircaixa")
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Public Sub fltCotacoes_Click()
On Error GoTo Erro
    
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If
      
    If UsuarioCaixa Then
            Form1.FAZ = "S"
            Abre_Modulo_Checkout ("Check_Out")
            End
    Else
       nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer recebimentos no Modulo de Check-Out", 5, "Acesso Negado", "")
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub fltOrcamentos_Click()
On Error GoTo Erro
    
    If UsuarioCaixa Then
      Form1.FAZ = "S"
      If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.LojaAtual.Recordset!codigo, "Orçamento") = True Then
          If Form1.Verivica_Status_OperadorCaixa(CInt(CodOperadorCaixa), Form1.LojaAtual.Recordset!codigo) = True Then
              Abre_Modulo_Venda ("Orçamento")
          Else
              nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto em seu nome no momento.", 5, "Acesso Negado", "")
          End If
      Else
          nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
      End If
    Else
       nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer recebimentos no Modulo de Orçamento", 5, "Acesso Negado", "")
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub fltVendas_Click()
On Error GoTo Erro
    
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If
    
    If UsuarioCaixa Then
      Form1.FAZ = "S"
      If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.LojaAtual.Recordset!codigo, "Venda") = True Then
          If Form1.Verivica_Status_OperadorCaixa(CInt(CodOperadorCaixa), Form1.LojaAtual.Recordset!codigo) = True Then
              Abre_Modulo_Venda ("Venda")
          Else
              nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto em seu nome no momento.", 5, "Acesso Negado", "")
          End If
      Else
          nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
      End If
    Else
       nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer recebimentos no Modulo de Venda", 5, "Acesso Negado", "")
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Cotacoes_Click(Index As Integer)
On Error GoTo Erro
    
    Form1.FAZ = "S"
    If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.LojaAtual.Recordset!codigo, "Cotação") = True Then
        Abre_Modulo_Venda ("Cotação")
    Else
        nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub frMenu_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub manutencaoVendedor_Click()
    Abre_Modulo_Venda ("ManutencaoComissaoVendedor")
End Sub

Private Sub MemoriaECF_Click(Index As Integer)
On Error GoTo Erro
    
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If
    
    If UCase(vECF) = "DARUMA" Or UCase(vECF) = "BEMATECH MP20 FI" Or UCase(vECF) = "BEMATECH MP20 FII" Then
       Abre_Modulo_Venda ("dlLeMF")
    Else
        MsgBox "Função de leitura de Memória Fiscal abilitada apenas para impressoras Daruma.", vbInformation, "DinnamuS Fiscal"
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub mnAgenda_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Venda ("frmAgenda")
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub mnCheckOut_Click(Index As Integer)
On Error GoTo Erro
    fltCotacoes_Click
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub mnItensServicos_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Venda ("CadItemServ")
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Notafiscal1a_Click()
    Abre_Modulo_Venda ("frmNotaFiscal")
End Sub

Private Sub objetoServico_Click()
    Abre_Modulo_Venda ("CadItemServ")
End Sub

Private Sub Orcamentos_Click(Index As Integer)
On Error GoTo Erro
    fltOrcamentos_Click
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub orcRecebidos_Click(Index As Integer)
On Error GoTo Erro
    If UsuarioCaixa Then
       Abre_Modulo_Venda ("ImpRelOrc")
    Else
       nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer recebimentos no Modulo de Orçamentos Recebidos", 5, "Acesso Negado", "")
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub orcUnificados_Click(Index As Integer)
On Error GoTo Erro
    If UsuarioCaixa Then
      If Form1.Verivica_Status_Caixa(Form1.CODCAIXA, Form1.LojaAtual.Recordset!codigo, "Unificado") = True Then
          If Form1.LojaAtual.Recordset!ConsultarTodasLojas Then
          
          Else
              Form1.FAZ = "S"
              Abre_Modulo_Venda ("Unificado")
          End If
      Else
          nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
      End If
    Else
       nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer recebimentos no Modulo de Orçamentos Unificados", 5, "Acesso Negado", "")
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub os_Click()
If UsuarioCaixa Then
    If Form1.Verivica_Status_Caixa(Form1.CODCAIXA, Form1.LojaAtual.Recordset!codigo, "Unificado") = True Then
        Abre_Modulo_Venda_Antiga ("AtendimentoServicos")
    Else
        nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
    End If
Else
       nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Abrir OS", 5, "Acesso Negado", "")
End If

End Sub

Private Sub relatorioEntrega_Click()
Abre_Modulo_Venda ("frmRelEntrega")
End Sub

Private Sub relcomissao_Click()
Abre_Modulo_Venda ("RelatorioComissaoOS")
End Sub

Private Sub ResumoCotacoes_Click()
Abre_Modulo_Venda ("frmResumoCotacao")
End Sub

Private Sub ResumoGeral_Click(Index As Integer)
On Error GoTo Erro
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para o modulo de Resumo de caixa", 5, "Acesso Negado", "")
        Exit Sub
    Else
        Abre_Modulo_Venda ("ConsultaGeralCaixa")
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub reajPreco_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Venda ("CotCanceladas")
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub ResCaixa_Click(Index As Integer)
On Error GoTo Erro
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para o modulo de Resumo de caixa", 5, "Acesso Negado", "")
        Exit Sub
    Else
        Abre_Modulo_Venda ("Resumo_Caixa")
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Sair_Click(Index As Integer)
    Unload Me
End Sub

Private Sub tabelacomissaoservico_Click()
Abre_Modulo_Venda ("TabelaDeGrupoDeServicos")
End Sub

Private Sub tabeladecomissaoProdutoGrupo_Click()
 Abre_Modulo_Venda ("ComissaoDeGrupoProdutos")
End Sub

Private Sub TrocarOp_Click()
 Abre_Modulo_Venda ("TrocarOperadorCaixa")
End Sub

Private Sub Vendas_Click(Index As Integer)
On Error GoTo Erro
    fltVendas_Click
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub consPrecos_Click(Index As Integer)
On Error GoTo Erro
    Abre_Modulo_Venda ("ConsultarEstoque")
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Debitos_Click(Index As Integer)
On Error GoTo Erro
    If UsuarioCaixa Then
       Abre_Modulo_Venda ("DebitoCliente")
    Else
       nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer lançamentos de debitos de clientes", 5, "Acesso Negado", "")
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub CancelarCupom_Click(Index As Integer)
On Error GoTo Erro
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If
    
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer Cancelamento de Cupons Fiscais", 5, "Acesso Negado", "")
        Exit Sub
    Else
        nRet = VerificaAcesso("CancelarCupom")
        If nRet = 0 Then
            MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
            Exit Sub
        Else
            Abre_Modulo_Venda ("CancelaCupomFiscal")
        End If
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub X_Click(Index As Integer)
On Error GoTo Erro
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If

    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer Leitura X", 5, "Acesso Negado", "")
        Exit Sub
    Else
        nRet = VerificaAcesso("LeituraX")
        If nRet = 0 Then
            MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
            Exit Sub
        Else
            Abre_Modulo_Venda ("LeituraX")
        End If
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Z_Click(Index As Integer)
On Error GoTo Erro
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If
    
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Fazer Redução Z", 5, "Acesso Negado", "")
        Exit Sub
    Else
        nRet = VerificaAcesso("ReduçãoZ")
        If nRet = 0 Then
            MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
            Exit Sub
        Else
            Abre_Modulo_Venda ("reducaoZ")
        End If
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub mnAbrirCaixa_Click(Index As Integer)
On Error GoTo Erro
    fltCaixa_Click
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub ControleCaixa_Click(Index As Integer)
On Error GoTo Erro
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para o mudulo de Caixa", 5, "Acesso Negado", "")
        Exit Sub
    Else
        Abre_Modulo_Venda ("Controle_Caixa")
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub EncerraCaixa_Click(Index As Integer)
On Error GoTo Erro
    If LocalizaJanelasAbertas = True Then
        Exit Sub
    End If
    
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Encerra o ECF", 5, "Acesso Negado", "")
        Exit Sub
    Else
        Abre_Modulo_Venda ("EncerraCaixa")
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Atendimento_Click(Index As Integer)
On Error GoTo Erro
    If Not UsuarioCaixa Then
        nRet = mensagem_Dinnamus("USUARIO NÃO POSSUI CADASTRO DE CAIXA para Encerra o ECF", 5, "Acesso Negado", "")
        Exit Sub
    Else
        If Form1.Verivica_Status_Caixa(Form1.CODCAIXA, Form1.LojaAtual.Recordset!codigo, "Unificado") = True Then
            Abre_Modulo_Venda ("AtendimentoServicos")
        Else
            nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
        End If
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
End Sub

