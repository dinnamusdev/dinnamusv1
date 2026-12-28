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
      Height          =   420
      Left            =   4440
      Top             =   420
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   741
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
      Left            =   0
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

Dim PrimeiraCarga As Integer
Public vMensagemAbertura As String
Public vECF As String
Public ControleTEF As String
Public nLetra As Integer
Public CodUsuario As String
Public CodOperadorCaixa As String
Public vPrimeiraCarga As String
Public vNomeUsuario As String
Public vNomeUsuarioCaixa As String
Public vNomeLoja As String
Public vCodigoLoja As Integer
Public vTipoUsuario As String
Public vVendedorAcesso As Integer
Public mensagem_usuario As String
Public vImpressoraPadrao As String
Public vCaixaAcesso As Integer


Public Sub Ajusta_Tela()

On Error GoTo dkjfdkfdjk

    DoEvents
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
    
Exit Sub
dkjfdkfdjk:
MsgBox Err.Description
Resume Next

End Sub


Public Sub Abre_Modulo_Estoque(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
    'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
    'InputBox "", "", vStr
    vStr = CurDir & "\DinEstoque.exe "
    ValRet = Shell(vStr & ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Cadastro(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
    'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
    'InputBox "", "", vStr
    vStr = CurDir & "\DinCadastro.exe "
    ValRet = Shell(vStr & ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Financeiro(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
 '   InputBox "", "", vStr
    vStr = CurDir & "\DinFinanceiro.exe "
    ValRet = Shell(vStr & ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Venda(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
   Dim vStr As String
   ' vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
  'InputBox "", "", vStr
    vStr = CurDir & "\DinVendas.exe "
    ValRet = Shell(vStr & ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Abre_Modulo_Checkout(vFormulario As String)
On Error GoTo sdskj
    Dim ValRet
    Dim vStr As String
    'vStr = ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda
    'InputBox "", "", vStr
    vStr = CurDir & "\DinCheckOut.exe "
    ValRet = Shell(vStr & ControleTEF & "|#|" & EoPai & "|#|" & CODCAIXA & "|#|" & cPorta & "|#|" & vECF & "|#|" & nLetra & "|#|" & CodUsuario & "|#|" & CodOperadorCaixa & "|#|" & vPrimeiraCarga & "|#|" & vNomeUsuario & "|#|" & vNomeUsuarioCaixa & "|#|" & vNomeLoja & "|#|" & lojaAtual.Recordset!Codigo & "|#|" & vTipoUsuario & "|#|" & vFormulario & "|#|" & CodUsuarioCaixaVenda, vbNormalFocus)
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Barra_Logo_DblClick()
    SobreODinnamuS.Show 1
End Sub

Private Sub Barra_Logo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Barra_Logo.MousePointer = 99
End Sub
    
Private Sub Form_Activate()
On Error GoTo sdskj
        Ajusta_Tela
        If Len(Trim(Command)) <= 0 Then
            If PrimeiraCarga = 0 Then
                PrimeiraCarga = 1
                lojaAtual.Refresh
                
                Menu.Show 1
            End If
        Else
            If Command = "Carregando_pela_segunda_vez" Then
               PrimeiraCarga = 1
               lojaAtual.Refresh
               Menu.ativacao = 1
               texto.Visible = False
               Menu.lbAbertura.Visible = False
               Timer1.Enabled = False
               Form1.vTipoUsuario = "volta_da_cotacao"
               Menu.Show 1
            End If
        End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo sjksdjk
    lojaAtual.Refresh
    PortaAberta = "N"
    vVendedorAcesso = 0
    vCaixaAcesso = 0
    vPrimeiraCarga = "S"
    'If Not bInstalacaoValida Then
    '       If Not VerSeAInstalacaoEValida() Then
    '          Me.Visible = False
    '          Ativacao.Show 1
    '          Me.Visible = True
    '          If Not bInstalacaoValida Then
    '             End
    '          End If
    '       End If
    'End If
Exit Sub
sjksdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Terminate()
End
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo djkdfjkdf

nRet = Auditar("DINNAMUS", "SAIU DO SISTEMA")
End

Exit Sub
djkdfjkdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Resize()
    Ajusta_Tela
End Sub

Private Sub Timer1_Timer()
On Error GoTo djkdfjkdf
    If nLetra < 40 Then
        If Len(Trim(texto)) < Len(Trim(vMensagemAbertura)) Then
           texto = Left(vMensagemAbertura, nLetra)
        End If
        nLetra = nLetra + 1
    Else
       Timer1.Enabled = False
       If Get_FormatoData <> "dd/MM/yy" Or Get_DigitoNumero <> "." Or Get_AgrupamentoNumero <> "," Or Get_DigitoDinheiro <> "." Or Get_AgrupamentoDinheiro <> "," Then
            If MsgBox("Foi verificado que as Configurações Regionais de seu computador encontra-se fora do padrão do sistema. Você deseja que o sistema ajuste estas configurações?", vbCritical + vbYesNo, "Automação - DinnamuS") = vbYes Then
                nRet = Set_AgrupamentoDinheiro(",")
                nRet = Set_AgrupamentoNumero(",")
                nRet = Set_DigitoDinheiro(".")
                nRet = Set_DigitoNumero(".")
                nRet = Set_FormatoData("dd/MM/yy")
            End If
       End If
       texto.Visible = False
       Menu.lbAbertura.Visible = False
       Menu.fmOpcoes.Visible = True
       Menu.FlatBttn1.Visible = True
       Menu.fltSair.Visible = True
       Menu.FlatBttn24.Visible = True
       frmControle.Show 1
    End If
Exit Sub
djkdfjkdf:
MsgBox Err.Description
Resume Next
End Sub

Function VerPermissao(nIndice As Integer) As Integer
           cUsuario = frmControle.data1.Recordset!sigla
           Permissoes.Recordset.MoveFirst
           Permissoes.Recordset.Find ("codusuario='" & cUsuario & "' and codmodulo='" & nIndice & "'")
           If Not Permissoes.Recordset.EOF Then
              VerPermissao = 1
           Else
              MsgBox "Usuário não tem permissão de acesso a este modulo", vbInformation
              VerPermissao = 0
           End If
End Function
Public Function Setar_Caixa_Aberto_Pelo_Operador(nCodigoOperadorCaixa As Integer, nLoja As Integer) As Integer
On Error GoTo sdkjdsk

abrirCX.RecordSource = "select codigo from caixas where operadorcx=" & nCodigoOperadorCaixa & " and loja=" & nLoja
abrirCX.Refresh
With abrirCX.Recordset
     If .RecordCount > 0 Then
        Form1.CODCAIXA = !Codigo
     End If
End With

Exit Function
sdkjdsk:
MsgBox Err.Description & "-" & Verifica_Caixa_Aberto_Pelo_Operador


End Function
Public Function Verivica_Status_Caixa(Cod_ObjCaixa As Integer, Cod_Loja As Integer, Nome_Formulario As String) As Boolean
On Error GoTo Erro

'***************NOVO CODIGO PARA VERIFICAR A SE O CAIXA ESTA ABERTO
abrirCX.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND loja=" & Cod_Loja
abrirCX.Refresh
If abrirCX.Recordset.RecordCount = 0 Then
    Verivica_Status_Caixa = False
    Exit Function
Else
    '*************** CODIGO PARA VERIFICAR A SE O OBJETOCAIXA INFORMADO ESTA ABERTO
    If abrirCX.Recordset!OperadorCX = CodUsuario Then
        Form1.CODCAIXA = abrirCX.Recordset!Codigo
        Cod_ObjCaixa = abrirCX.Recordset!Codigo
    End If
    If Cod_ObjCaixa = 0 And Nome_Formulario = "Cotação" Then
        Verivica_Status_Caixa = True
        vECF = IIf(IsNull(abrirCX.Recordset!impressorafiscal), "", Trim(abrirCX.Recordset!impressorafiscal))
        Exit Function
    Else
        abrirCX.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND codigo = " & Cod_ObjCaixa & " and loja=" & Cod_Loja
        abrirCX.Refresh
        If abrirCX.Recordset.RecordCount = 0 Then
            Verivica_Status_Caixa = False
            Exit Function
        Else
            Form1.vECF = abrirCX.Recordset!impressorafiscal
            Form1.cPorta = abrirCX.Recordset!Porta
            Form1.ControleTEF = IIf(abrirCX.Recordset!AbilitarTEF = True, "S", "")
        End If
    End If
End If

abrirCX.RecordSource = "select * from abrirCaixa where codigo=null"
abrirCX.Refresh

Verivica_Status_Caixa = True

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

Public Function Verivica_Status_OperadorCaixa(Cod_Operadorcaixa As Integer, Cod_Loja As Integer) As Boolean
On Error GoTo Erro

'***************NOVO CODIGO PARA VERIFICAR A SE O OPERADOR DE CAIXA POSSUI UM CAIXA ABERTO
abrirCX.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND OperadorCX=" & Cod_Operadorcaixa & " AND loja=" & Cod_Loja
abrirCX.Refresh
If abrirCX.Recordset.RecordCount = 0 Then
    Verivica_Status_OperadorCaixa = False
    Exit Function
End If

abrirCX.RecordSource = "select * from abrirCaixa where codigo=null"
abrirCX.Refresh

Verivica_Status_OperadorCaixa = True

Exit Function
Erro:
MsgBox Err.Description
Resume Next
End Function

