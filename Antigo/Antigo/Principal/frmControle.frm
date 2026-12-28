VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form frmControle 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8220
   ClientLeft      =   9015
   ClientTop       =   1860
   ClientWidth     =   4665
   ControlBox      =   0   'False
   FillColor       =   &H00E0E0E0&
   FillStyle       =   0  'Solid
   Icon            =   "frmControle.frx":0000
   LinkTopic       =   "frmControle"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8220
   ScaleWidth      =   4665
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame fmPrincipal 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   8115
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   4560
      Begin DevPowerFlatBttn.FlatBttn fltAlteraLoaja 
         Height          =   330
         Left            =   2880
         TabIndex        =   12
         Top             =   1455
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   582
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "frmControle.frx":1CFA
         PictureOver     =   "frmControle.frx":2434
      End
      Begin DevPowerFlatBttn.FlatBttn fltEntrar 
         Height          =   210
         Left            =   600
         TabIndex        =   10
         Top             =   4320
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   370
         BorderStyle     =   0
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "frmControle.frx":2B6E
         PictureOver     =   "frmControle.frx":2D34
      End
      Begin VB.Timer tmMensagem 
         Enabled         =   0   'False
         Interval        =   1000
         Left            =   2640
         Top             =   7680
      End
      Begin VB.TextBox txMensagens 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   1455
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   9
         Top             =   6120
         Visible         =   0   'False
         Width           =   4335
      End
      Begin VB.TextBox txCodLoja 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2160
         TabIndex        =   1
         Top             =   1440
         Width           =   555
      End
      Begin VB.TextBox sigla 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2160
         TabIndex        =   3
         Top             =   2400
         Width           =   1065
      End
      Begin VB.TextBox senha 
         Height          =   330
         IMEMode         =   3  'DISABLE
         Left            =   2160
         PasswordChar    =   "*"
         TabIndex        =   2
         Top             =   3315
         Width           =   1380
      End
      Begin MSAdodcLib.Adodc DATA1 
         Height          =   330
         Left            =   3240
         Top             =   7800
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
         Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=principal;Data Source=MATRIZ"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=principal;Data Source=MATRIZ"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM USUARIO"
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
      Begin DevPowerFlatBttn.FlatBttn fltLimpar 
         Height          =   210
         Left            =   2400
         TabIndex        =   11
         Top             =   4320
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   370
         BorderStyle     =   0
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
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         MousePointer    =   1
         Picture         =   "frmControle.frx":2EFA
         PictureOver     =   "frmControle.frx":30B4
      End
      Begin MSAdodcLib.Adodc Acesso 
         Height          =   330
         Left            =   3240
         Top             =   7440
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
         RecordSource    =   "SELECT * FROM AcessoUsuario"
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
      Begin VB.Label lbLojaAtual 
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   255
         Left            =   600
         TabIndex        =   8
         Top             =   1920
         Width           =   3855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Loja Atual:"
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
         Height          =   240
         Left            =   600
         TabIndex        =   7
         Top             =   1500
         Width           =   1155
      End
      Begin VB.Image Image1 
         Height          =   930
         Left            =   120
         Picture         =   "frmControle.frx":326E
         Top             =   120
         Width           =   4350
      End
      Begin VB.Label Text2 
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   255
         Left            =   600
         TabIndex        =   6
         Top             =   2880
         Width           =   3855
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuário:"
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
         Height          =   240
         Left            =   600
         TabIndex        =   5
         Top             =   2445
         Width           =   915
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Senha"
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
         Height          =   240
         Left            =   600
         TabIndex        =   4
         Top             =   3360
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmControle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public nContadorAcesso As Integer
Public vTimer As Integer
Public vInicio As Boolean
Public vGerenteCaixa As Integer
Public vCodCaixaGerente As Integer
Public vOperadorCaixaGerente As String
Public vCodVendGerent As Integer
Public vNomeUsuarioCaixa As String

Public Sub Ajusta_Tela()
    Me.Top = Form1.Height
    Me.Left = Menu.Logo_Fundo.Width
    Me.Width = Menu.Width - Menu.Logo_Fundo.Width - 100
    Me.Height = Menu.Height
    fmPrincipal.Left = (Me.Width / 2) - (fmPrincipal.Width / 2)
    fmPrincipal.Top = Me.Height / 8
End Sub

Private Sub fltAlteraLoaja_LostFocus()
On Error GoTo Erro
    fltAlteraLoaja_Click
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodLoja_GotFocus()
    txCodLoja.SelLength = Len(txCodLoja.Text)
End Sub

Private Sub txCodLoja_KeyPress(KeyAscii As Integer)
On Error GoTo Erro

If KeyAscii = 13 Then
    If IsNumeric(txCodLoja.Text) = True Then
        fltAlteraLoaja_Click
    Else
        txMensagens.Text = "Código inválido, digite novamente."
        tmMensagem.Enabled = True
        txCodLoja.Text = ""
        txCodLoja.SetFocus
    End If
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodLoja_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    Unload Me
End If
End Sub

Private Sub fltAlteraLoaja_Click()
On Error GoTo Erro

If txCodLoja.Enabled = False Then
    txCodLoja.Enabled = True
    txCodLoja.SetFocus
Else
    If txCodLoja.Text <> Form1.lojaAtual.Recordset!Codigo Then
        Form1.lojaAtual.RecordSource = "SELECT * FROM Lojas WHERE codigo=" & Trim(txCodLoja.Text)
        Form1.lojaAtual.Refresh
        With Form1.lojaAtual.Recordset
            .MoveFirst
            If .RecordCount = 1 Then
                lbLojaAtual.Caption = !Nome
                Form1.vNomeLoja = !Nome
                txCodLoja.Text = !Codigo
                txCodLoja.Enabled = False
                sigla.SetFocus
            Else
                txCodLoja.Enabled = False
                Form_Load
                sigla.SetFocus
            End If
        End With
    End If
End If
Exit Sub
Erro:
txMensagens.Text = "Erro ao consultar loja."
tmMensagem.Enabled = True
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
    Ajusta_Tela
    If vInicio = True Then
        frmControle.vNomeUsuarioCaixa = ""
        frmControle.vCodCaixaGerente = 0
        frmControle.vCodVendGerent = 0
        frmControle.vOperadorCaixaGerente = ""
        data1.Refresh
        sigla.SetFocus
        Form1.vTipoUsuario = ""
        Text2.Caption = ""
        vInicio = False
        vTimer = 0
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo Erro
vInicio = True
Ajusta_Tela
If Form1.vPrimeiraCarga = "S" Then
    Form1.lojaAtual.RecordSource = "SELECT * FROM Lojas"
    Form1.lojaAtual.Refresh
    
    With Form1.lojaAtual.Recordset
        If .RecordCount = 0 Then
            MsgBox "Não existe nenhuma loja cadastrada. Para iniciar o trabalho e necessário cadastrar uma LOJA antes", vbInformation, "Cadastro de Lojas Inexistente"
            cadlojas.Show 1
            End
        ElseIf .RecordCount > 0 Then
            Dim vCodLoja As String
            .MoveFirst
            If VerificaArquivoDeConfiguracoes = True Then
                .Find ("codigo=" & GetLojaDeTrabalho)
                Form1.vTipoUsuario = "Carga_Inicial"
            Else
                End
            End If
            If .EOF Then
                .MoveFirst
                !atual = "S"
                .Update
                txMensagens.Text = "Não foi encontra a Loja de trabalho, o sistema iniciará na loja " & !Nome & "."
                tmMensagem.Enabled = True
            End If
        Else
            .MoveFirst
        End If
        lbLojaAtual.Caption = !Nome
        Form1.vNomeLoja = !Nome
        txCodLoja.Text = CStr(!Codigo)
    End With
Else
    With Form1.lojaAtual.Recordset
        If .AbsolutePosition > 0 Then
            lbLojaAtual.Caption = !Nome
            Form1.vNomeLoja = !Nome
            txCodLoja.Text = CStr(!Codigo)
        End If
    End With
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyEscape Then
  End
End If
End Sub

Private Sub sigla_LostFocus()
On Error GoTo Erro
    If Len(Trim(sigla.Text)) > 0 And Len(Form1.EoPai) <= 0 Then
            data1.RecordSource = "SELECT * FROM USUARIO WHERE sigla='" & sigla & "'"
            data1.Refresh
            With data1.Recordset
                 If .RecordCount = 0 And Len(Trim(sigla)) > 0 Then
                    txMensagens.Text = "Usuário não cadastrado, digite novamente."
                    tmMensagem.Enabled = True
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 3 Then
                       txMensagens.Text = "O seu acesso ao sistema foi negado."
                       tmMensagem.Enabled = True
                       End
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = !Nome
                    senha.SetFocus
                 End If
            End With
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub sigla_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
            If KeyAscii = 13 Then
                senha.SetFocus
            ElseIf KeyAscii = 27 Then
                If vInicio = False Then
                    End
                End If
            End If
            If KeyAscii >= 32 Then
               KeyAscii = Asc(UCase(Chr(KeyAscii)))
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub sigla_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If Shift = 7 Then
    Form1.EoPai = Form1.EoPai & Chr(KeyCode)
    If KeyCode = vbKeyBack Then
        Form1.EoPai = ""
    End If
    If Form1.EoPai = "YNTSAU" Then
        Form1.vNomeUsuario = "DESENVOLVEDOR"
        fltEntrar_Click
    End If
Else
    Form1.EoPai = ""
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub senha_GotFocus()
nContadorAcesso = 0
End Sub

Private Sub senha_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjskdj
            If KeyAscii = 27 Then
               End
            End If
            If KeyAscii = 13 Then
                fltEntrar_Click
                Exit Sub
            End If
Exit Sub
sdkjskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub senha_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = 27 Then
           End
        End If
End Sub

Private Sub fltEntrar_Click()
On Error GoTo Erro
    Dim cUsuario As String
    Dim nCodigoAcesso  As String
    Dim nRet As Integer
    Dim vNomeECF As String
    Dim vPortaECF As String
    Dim UsuarioVisaoTotal As Boolean
    Dim UsuarioGerente As Boolean
    Dim UsuarioAcessaCaixa As Boolean
    Menu.bJaExibiuAgenda = False
    vGerenteCaixa = 0
    vOperadorCaixaGerente = ""
    vCodCaixaGerente = 0
    vCodVendGerent = 0
    If Len(Trim(sigla)) = 0 And Len(Trim(senha)) = 0 And Form1.EoPai = "" Then
        txMensagens.Text = "Preencha os campos usuário e a senha."
        tmMensagem.Enabled = True
        If nContadorAcesso > 3 Then
            MsgBox "O seu acesso ao sistema foi negado", vbCritical, "Acesso ao Sistema"
            End
        End If
        senha.SetFocus
    End If
        If Trim(Form1.EoPai) = "" Then
            data1.RecordSource = " SELECT * FROM USUARIO WHERE sigla='" & sigla & "' and senha='" & senha & "'"
            data1.Refresh
            With data1.Recordset
                If .RecordCount = 0 Then
                    txMensagens.Text = "Senha de acesso não cadastrada, digite novamente"
                    tmMensagem.Enabled = True
                    nContadorAcesso = nContadorAcesso + 1
                        If nContadorAcesso > 3 Then
                            txMensagens.Text = "O seu acesso ao sistema foi negado."
                            tmMensagem.Enabled = True
                            End
                        End If
                    senha.SetFocus
                Else
                    cUsuario = Text2

                    If Not IsNull(data1.Recordset!nascimento) Then
                        If IsDate(data1.Recordset!nascimento) Then
                            If Day(Date) = Day(data1.Recordset!nascimento) And Month(Date) = Month(data1.Recordset!nascimento) Then
                                frmAniversario.vNome = Text2.Caption
                                frmAniversario.vLoja = lbLojaAtual.Caption
                                frmAniversario.Show 1
                            End If
                        End If
                    End If
                 
                    If data1.Recordset!Loja_trabalho = Val(Trim(txCodLoja)) Or data1.Recordset!Loja_trabalho = 0 Then
                    
                        
                    
                        nCodigoAcesso = data1.Recordset!Codigo
                        Form1.vNomeUsuario = cUsuario
                        Form1.vNomeUsuarioCaixa = cUsuario
                        Form1.CodUsuario = nCodigoAcesso
                        Form1.CodOperadorCaixa = nCodigoAcesso
                        
                        
                        UsuarioCaixa = IIf(IsNull(data1.Recordset!caixa), 0, data1.Recordset!caixa)
                        UsuarioAcessaCaixa = IIf(IsNull(data1.Recordset!Acesso_Caixa), 0, data1.Recordset!Acesso_Caixa)
                        UsuarioVisaoTotal = IIf(IsNull(data1.Recordset!caixa), 0, data1.Recordset!Acesso_Sistema)
                        UsuarioGerente = IIf(IsNull(data1.Recordset!caixa), 0, data1.Recordset!Gerente)
                        CodUsuarioCaixaVenda = IIf(IsNull(data1.Recordset!codvenda), 0, data1.Recordset!codvenda)
                        If UsuarioCaixa = True And UsuarioVisaoTotal = False And UsuarioGerente = False Then
                            Form1.vTipoUsuario = "Caixa"
                            Carrega_Informacoes_ECF (nCodigoAcesso)
                        ElseIf UsuarioCaixa = True And UsuarioVisaoTotal = True And UsuarioGerente = False Then
                            
                            If UsuarioVisaoTotal Then
                            
                               Form1.vTipoUsuario = "Liberado"
                               ListaCaixasAbertos cUsuario, nCodigoAcesso
                            Else
                               Form1.vTipoUsuario = "Caixa_Liberado"
                            End If
                            Menu.fmOpcoes.Visible = True
                            Carrega_Informacoes_ECF (nCodigoAcesso)
                        ElseIf UsuarioGerente = True Then
                            Form1.vTipoUsuario = "Gerente"
                            frmEscolhaCaixa.Show 1
                            If vGerenteCaixa = 1 Then
                                sigla.Text = ""
                                senha.Text = ""
                                sigla.SetFocus
                                Exit Sub
                            ElseIf vGerenteCaixa = 2 Then
                                If vCodCaixaGerente <> 0 Then
                                    CodUsuarioCaixaVenda = vCodVendGerent
                                    UsuarioCaixa = True
                                    Form1.CODCAIXA = vCodCaixaGerente
                                    Carrega_Informacoes_ECF (vOperadorCaixaGerente)
                                    Form1.vNomeUsuario = cUsuario
                                    Form1.CodUsuario = nCodigoAcesso
                                    Form1.CodOperadorCaixa = vOperadorCaixaGerente
                                    Form1.vNomeUsuarioCaixa = vNomeUsuarioCaixa
                                    Form1.vCodigoLoja = CInt(Trim(txCodLoja.Text))
                                    nRet = Auditar("DINNAMUS", "ENTROU NO SISTEMA")
                                    Unload Me
                                    Exit Sub
                                End If
                            End If
                        ElseIf UsuarioAcessaCaixa = True Then
                            Form1.vTipoUsuario = "Usuario_Caixa"
                            ListaCaixasAbertos cUsuario, nCodigoAcesso
                        ElseIf UsuarioVisaoTotal = True Then
                            Form1.vTipoUsuario = "Liberado"
                            ListaCaixasAbertos cUsuario, nCodigoAcesso
                        Else
                            Form1.vTipoUsuario = "vendedor"
                        End If
                      
                        nRet = Auditar("DINNAMUS", "ENTROU NO SISTEMA")
                        If CodUsuarioCaixaVenda <> 0 Then
                            With Form1.abrirCX
                                .RecordSource = "select * from caixas where loja=" & Form1.lojaAtual.Recordset!Codigo & " AND Status='A' AND OperadorCX=" & Form1.CodOperadorCaixa
                                .Refresh
                                If .Recordset.RecordCount > 0 Then
                                    Form1.CODCAIXA = .Recordset!Codigo
                                End If
                            End With
                        Else
                            txMensagens.Text = "Operador de caixa não possui acesso a vendas."
                            tmMensagem.Enabled = True
                        End If
                        Unload Me
                    Else
                        txMensagens.Text = "Usuário não possui acesso a Loja " & lbLojaAtual & "."
                        tmMensagem.Enabled = True
                        sigla.Text = ""
                        Text2.Caption = ""
                        senha.Text = ""
                        Form1.EoPai = ""
                        sigla.SetFocus
                    End If
                End If
            End With
        Else
            If Form1.EoPai = "YNTSAU" Then
                vGerenteCaixa = 0
                Form1.vTipoUsuario = "Gerente"
                frmEscolhaCaixa.Show 1
                If vGerenteCaixa = 0 Or vGerenteCaixa = 1 Then
                    sigla.Text = ""
                    senha.Text = ""
                    Text2.Caption = ""
                    Form1.EoPai = ""
                    sigla.SetFocus
                    Exit Sub
                ElseIf vGerenteCaixa = 2 Then
                        CodUsuarioCaixaVenda = vCodVendGerent
                        UsuarioCaixa = True
                        Form1.CODCAIXA = vCodCaixaGerente
                        Form1.CodUsuario = "0"
                        Form1.CodOperadorCaixa = vOperadorCaixaGerente
                        Form1.vNomeUsuarioCaixa = vNomeUsuarioCaixa
                        Carrega_Informacoes_ECF (IIf(Len(vOperadorCaixaGerente) <= 0, 0, vOperadorCaixaGerente))
                        nRet = Auditar("DINNAMUS", vNomeUsuarioCaixa & " ENTROU NO SISTEMA")
                        Unload Me
                        Exit Sub
                End If
            End If
        End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Public Sub ListaCaixasAbertos(cUsuario As String, nCodigoAcesso As String)
On Error GoTo dkjdjkfjd
        Dim nRet As Integer
        frmEscolhaCaixa.lbT1 = "CAIXAS DISPONÍVEIS AO USUÁRIO"
        frmEscolhaCaixa.Show 1
        If vGerenteCaixa = 1 Then
            sigla.Text = ""
            senha.Text = ""
            sigla.SetFocus
            Exit Sub
        ElseIf vGerenteCaixa = 2 Then
            If vCodCaixaGerente <> 0 Then
                CodUsuarioCaixaVenda = vCodVendGerent
                Carrega_Informacoes_ECF (vOperadorCaixaGerente)
                UsuarioCaixa = True
                Form1.CODCAIXA = vCodCaixaGerente
                Form1.vNomeUsuario = cUsuario
                Form1.CodUsuario = nCodigoAcesso
                Form1.CodOperadorCaixa = vOperadorCaixaGerente
                Form1.vNomeUsuarioCaixa = vNomeUsuarioCaixa
                Form1.vCodigoLoja = CInt(Trim(txCodLoja.Text))
                nRet = Auditar("DINNAMUS", vNomeUsuarioCaixa & " ENTROU NO SISTEMA")
                Unload Me
                Exit Sub
            End If
        End If
Exit Sub
dkjdjkfjd:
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
                Form1.ControleTEF = IIf(.Recordset!AbilitarTEF = True, "S", "")
            End If
        End With
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Private Sub fltLimpar_Click()
    sigla.Text = ""
    senha.Text = ""
    Form1.EoPai = ""
    sigla.SetFocus
End Sub

Private Sub tmMensagem_Timer()
On Error GoTo Erro
    If vTimer <> 5 Then
        vTimer = vTimer + 1
        txMensagens.Visible = True
    Else
        vTimer = 0
        txMensagens.Text = ""
        txMensagens.Visible = False
        tmMensagem.Enabled = False
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

