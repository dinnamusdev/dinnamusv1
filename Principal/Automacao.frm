VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
Begin VB.Form Menu 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "DinnamuS - Automação"
   ClientHeight    =   7275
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
   Icon            =   "Automacao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Palette         =   "Automacao.frx":1CFA
   ScaleHeight     =   7275
   ScaleWidth      =   11595
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   225
      Top             =   5475
   End
   Begin DevPowerFlatBttn.FlatBttn fltSair 
      Height          =   270
      Left            =   10350
      TabIndex        =   15
      Top             =   0
      Visible         =   0   'False
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   476
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "&Sair do Sistema"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      PlaySounds      =   0   'False
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin DevPowerFlatBttn.FlatBttn FlatBttn1 
      Height          =   270
      Left            =   8385
      TabIndex        =   1
      Top             =   15
      Visible         =   0   'False
      Width           =   780
      _ExtentX        =   1376
      _ExtentY        =   476
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "&Usuário"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin DevPowerFlatBttn.FlatBttn FlatBttn24 
      Height          =   270
      Left            =   9225
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   476
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "&Loja Atual"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      PlaySounds      =   0   'False
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin VB.Frame fmOpcoes 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   7095
      Left            =   6540
      TabIndex        =   4
      Top             =   -15
      Visible         =   0   'False
      Width           =   4995
      Begin VB.CommandButton btO 
         BackColor       =   &H00000000&
         Caption         =   "&O"
         Height          =   375
         Left            =   1800
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   6600
         Width           =   375
      End
      Begin VB.CommandButton btf 
         BackColor       =   &H00000000&
         Caption         =   "&F"
         Height          =   375
         Left            =   1440
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   6600
         Width           =   375
      End
      Begin VB.CommandButton btV 
         BackColor       =   &H00000000&
         Caption         =   "&V"
         Height          =   375
         Left            =   1080
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   6600
         Width           =   375
      End
      Begin VB.CommandButton btE 
         BackColor       =   &H00000000&
         Caption         =   "&E"
         Height          =   375
         Left            =   720
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   6600
         Width           =   375
      End
      Begin VB.CommandButton btC 
         BackColor       =   &H00000000&
         Caption         =   "&C"
         Height          =   375
         Left            =   360
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   6600
         Width           =   375
      End
      Begin DevPowerFlatBttn.FlatBttn fltCadastro 
         Height          =   660
         Left            =   1275
         TabIndex        =   5
         Top             =   1920
         Width           =   3660
         _ExtentX        =   6456
         _ExtentY        =   1164
         BackColor       =   0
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
         Picture         =   "Automacao.frx":6790
         PictureOver     =   "Automacao.frx":6C13
      End
      Begin DevPowerFlatBttn.FlatBttn fltEstoque 
         Height          =   660
         Left            =   1275
         TabIndex        =   7
         Top             =   2700
         Width           =   3660
         _ExtentX        =   6456
         _ExtentY        =   1164
         BackColor       =   0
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
         Picture         =   "Automacao.frx":7096
         PictureOver     =   "Automacao.frx":74BC
      End
      Begin DevPowerFlatBttn.FlatBttn fltVendas 
         Height          =   660
         Left            =   1275
         TabIndex        =   8
         Top             =   3480
         Width           =   3660
         _ExtentX        =   6456
         _ExtentY        =   1164
         BackColor       =   0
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
         Picture         =   "Automacao.frx":78E2
         PictureOver     =   "Automacao.frx":7CF2
      End
      Begin DevPowerFlatBttn.FlatBttn fltFinanceiro 
         Height          =   660
         Left            =   1275
         TabIndex        =   9
         Top             =   4260
         Width           =   3660
         _ExtentX        =   6456
         _ExtentY        =   1164
         BackColor       =   0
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
         Picture         =   "Automacao.frx":8102
         PictureOver     =   "Automacao.frx":859B
      End
      Begin DevPowerFlatBttn.FlatBttn fltOutros 
         Height          =   660
         Left            =   1275
         TabIndex        =   10
         Top             =   5040
         Width           =   3660
         _ExtentX        =   6456
         _ExtentY        =   1164
         BackColor       =   0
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
         Picture         =   "Automacao.frx":8A34
         PictureOver     =   "Automacao.frx":8E1C
      End
      Begin DevPowerFlatBttn.FlatBttn sobreOSistema 
         Height          =   300
         Left            =   945
         TabIndex        =   16
         Top             =   0
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         AutoSize        =   0   'False
         BackColor       =   0
         Caption         =   "&Licença"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         PlaySounds      =   0   'False
         TextColor       =   16777215
         Object.ToolTipText     =   ""
      End
      Begin DevPowerFlatBttn.FlatBttn cmdAtualizar 
         Height          =   300
         Left            =   75
         TabIndex        =   18
         Top             =   15
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         AutoSize        =   0   'False
         BackColor       =   0
         Caption         =   "&Atualizar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         PlaySounds      =   0   'False
         TextColor       =   16777215
         Object.ToolTipText     =   ""
      End
      Begin VB.Image imgMenuModulos 
         Height          =   735
         Left            =   555
         Picture         =   "Automacao.frx":9204
         Stretch         =   -1  'True
         Top             =   720
         Width           =   4380
      End
   End
   Begin VB.Label lblMsgExpirar 
      BackStyle       =   0  'Transparent
      Caption         =   "O SISTEMA EXPIRAR EM 0 DIAS"
      BeginProperty Font 
         Name            =   "Small Fonts"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   360
      Left            =   90
      TabIndex        =   17
      Top             =   6765
      Width           =   6390
   End
   Begin VB.Image Logo_Fundo 
      Height          =   7665
      Left            =   0
      Picture         =   "Automacao.frx":A96D
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6495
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
      Top             =   660
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lbAbertura 
      BackStyle       =   0  'Transparent
      Caption         =   "Carregando o Sistema...Aguarde"
      ForeColor       =   &H0055D7F7&
      Height          =   270
      Left            =   8640
      TabIndex        =   2
      Top             =   0
      Visible         =   0   'False
      Width           =   2895
   End
End
Attribute VB_Name = "Menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ativacao As Integer
Public FormAberto As Boolean
Public bJaExibiuAgenda  As Boolean

Public Sub Ajusta_Tela()
    DoEvents
    Me.Top = Form1.Height
    Me.Width = Form1.Width
    Me.Height = Screen.Height - Form1.Height
    Me.Left = 0
    Logo_Fundo.Width = (Me.Width * 4) / 7
    Logo_Fundo.Height = Me.Height - 100
    fmOpcoes.Left = Logo_Fundo.Width
    fmOpcoes.Width = Me.Width - Logo_Fundo.Width - 150
    fmOpcoes.Height = Me.Height - 80
    lbAbertura.Left = Me.Width - lbAbertura.Width - 200
    fltSair.Left = Me.Width - fltSair.Width - 100
    FlatBttn24.Left = fltSair.Left - FlatBttn24.Width
    FlatBttn1.Left = FlatBttn24.Left - FlatBttn1.Width
    btC.Top = fmOpcoes.Height
    btE.Top = btC.Top
    btV.Top = btC.Top
    btf.Top = btC.Top
    btO.Top = btC.Top
    imgMenuModulos.Top = fmOpcoes.Height / 8
    imgMenuModulos.Left = fmOpcoes.Width - imgMenuModulos.Width - 100
    fltCadastro.Top = imgMenuModulos.Top + imgMenuModulos.Height + 250
    fltCadastro.Left = fmOpcoes.Width - fltCadastro.Width - 100
    fltEstoque.Top = fltCadastro.Top + fltCadastro.Height + 100
    fltEstoque.Left = fltCadastro.Left
    fltVendas.Top = fltEstoque.Top + fltEstoque.Height + 100
    fltVendas.Left = fltCadastro.Left
    fltFinanceiro.Top = fltVendas.Top + fltVendas.Height + 100
    fltFinanceiro.Left = fltCadastro.Left
    fltOutros.Top = fltFinanceiro.Top + fltFinanceiro.Height + 100
    fltOutros.Left = fltCadastro.Left
    lblMsgExpirar = Licenca_MSG_Expirar
    
    lblMsgExpirar.Top = Me.Height - 300
    If Len(Trim(lblMsgExpirar)) > 0 Then
        Timer1.Enabled = True
    Else
        Timer1.Enabled = False
    End If

End Sub

Private Sub Barra_Logo_DblClick()
If ativacao <> 0 Then
    SobreODinnamuS.Show 1
End If
End Sub

Private Sub Barra_Logo_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
If fmOpcoes.Visible = False Then
    Barra_Logo.MousePointer = 0
Else
    Barra_Logo.MousePointer = 99
End If
End Sub

Private Sub FlatBttn2_Click()

End Sub

Private Sub cmdAtualizar_Click()
frmDinUpdate.Show 1
End Sub

Private Sub Form_Activate()
On Error GoTo sdskj
           Ajusta_Tela
           
           If ativacao = 0 Then
              ativacao = 1
              vMensagemAbertura = "Dinamizando sua Empresa"
              nLetra = 1
              Form1.texto.Visible = True
              lbAbertura.Visible = True
              Form1.Timer1.Enabled = True
              vPrimeiraCarga = "S"
           Else
              vPrimeiraCarga = "N"
              Form1.lbNomeUsuario.Caption = vNomeUsuario
              Form1.lbNomeLoja.Caption = vNomeLoja
              'SendKeys "{enter}"
              'MsgBox "gerente"
              'If VerSeALojaEFilial(Form1.lojaAtual.Recordset!codigo, Form1.abrirCX.ConnectionString) Then
             '
             '       If vCaixaAcesso = 0 Then
             '           vCaixaAcesso = 1
             '           frmMenuVendas.Show 1
             '       Else
             '           vCaixaAcesso = 0
             '           nRet = Auditar("DINNAMUS", "SAIU DO SISTEMA")
             '           frmControle.Show 1
        '            End If
       '
              If vTipoUsuario = "Gerente" Or vTipoUsuario = "Liberado" Or vTipoUsuario = "Usuario_Caixa" Or vTipoUsuario = "Caixa_Liberado" Or Len(Form1.EoPai) > 0 Then
                    Form1.lbNomeUsuario.Visible = True
                    Form1.lbNomeLoja.Visible = True
                    fmOpcoes.Visible = True
                    Form1.lbUsuario.Visible = True
                    Form1.lbLoja.Visible = True
                    fltSair.Visible = True
                    FlatBttn24.Visible = True
                    FlatBttn1.Visible = True
                    If Not bJaExibiuAgenda Then
                       bJaExibiuAgenda = True
                       AcionaAgendaFinanceira
                    End If

               ElseIf vTipoUsuario = "Caixa" Then
                    If vCaixaAcesso = 0 Then
                        vCaixaAcesso = 1
                        frmMenuVendas.Show 1
                    Else
                        vCaixaAcesso = 0
                        nRet = Auditar("DINNAMUS", "SAIU DO SISTEMA")
                        frmControle.Show 1
                    End If

               ElseIf vTipoUsuario = "vendedor" Then
                    If vVendedorAcesso = 0 Then
                        Form1.FAZ = "S"
                        
                        If Form1.Verivica_Status_Caixa(Val(Form1.CODCAIXA), Form1.lojaAtual.Recordset!Codigo, "Cotação") = True Then
                            Abre_Modulo_Venda ("Cotação")
                            End
                        Else
                            nRet = mensagem_Dinnamus("Não existe nenhum caixa aberto no momento.", 5, "Acesso Negado", "")
                            frmControle.Show 1
                            Exit Sub
                        End If
                    End If
               ElseIf vTipoUsuario = "volta_da_cotacao" Then
                    vTipoUsuario = ""
                    vPrimeiraCarga = "S"
                    frmControle.Show 1
               ElseIf UCase(vTipoUsuario) = UCase("Carga_Inicial") Then
                    vTipoUsuario = ""
                     If FormAberto = False Then
                        frmControle.Show 1
                    End If
               Else
                    If FormAberto = False Then
                        frmControle.Show 1
                    End If
               End If
           End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub
Sub AcionaAgendaFinanceira()
On Error Resume Next
    nRet = VerificaAcesso("AgendaFinanceira", , True)
    If nRet = 1 Then
       frmConsultaFinanceira.Show 1
    End If
End Sub

Private Sub Form_Load()
bJaExibiuAgenda = False
End Sub

Private Sub Form_Resize()
Ajusta_Tela
End Sub

Private Sub FlatBttn1_Click()
On Error Resume Next
    nRet = Auditar("DINNAMUS", "SAIU DO SISTEMA")
    frmControle.Show 1
End Sub

Private Sub FlatBttn24_Click()
On Error GoTo dodfofdkj
        cadlojas.Show 1
Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub fltSair_Click()
End
End Sub

Private Sub btC_Click()
fltCadastro_Click
End Sub

Private Sub fltCadastro_Click()
frmMenuCad.Show 1
End Sub

Private Sub btE_Click()
fltEstoque_Click
End Sub

Private Sub fltEstoque_Click()
On Error GoTo dodfofdkj
frmMenuEstoq.Show 1
Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btV_Click()
fltVendas_Click
End Sub

Private Sub fltVendas_Click()
On Error GoTo dodfofdkj
    frmMenuVendas.Show 1
Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btF_Click()
fltFinanceiro_Click
End Sub

Private Sub fltFinanceiro_Click()
On Error GoTo dodfofdkj

frmMenuFinc.Show 1
Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub btO_Click()
fltOutros_Click
End Sub

Private Sub fltOutros_Click()
On Error GoTo dodfofdkj
        frmMenuOutros.Show 1
Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub sobreOSistema_Click()
On Error GoTo dodfofdkj
Dim clDadosContrato As New Collection

Set clDadosContrato = Licenca_ValidarLiberacao_DadosContrato()
If clDadosContrato.Count > 0 Then
    frmDadosLicenca.cmdLiberar.Visible = True
    frmDadosLicenca.cmdConfirmaContrato.Visible = False
    Set frmDadosLicenca.clDadosContrato = clDadosContrato
    frmDadosLicenca.Show 1
Else
    MsgBox "NÃO FOI POSSÍVEL CARREGAR OS DADOS DO CONTRATO", vbExclamation, "CONTRATO DE LICENÇA"
End If

Exit Sub
dodfofdkj:
MsgBox Err.Description

End Sub

Private Sub Timer1_Timer()
If lblMsgExpirar.ForeColor = &HFFFF& Then
    lblMsgExpirar.ForeColor = &HFFFFFF
Else
    lblMsgExpirar.ForeColor = &HFFFF&
End If
End Sub
