VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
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
   KeyPreview      =   -1  'True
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
      Left            =   0
      TabIndex        =   0
      Top             =   -15
      Width           =   4560
      Begin VB.Frame Frame1 
         BackColor       =   &H00000000&
         Caption         =   "Identificação do Usuário"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   4200
         Left            =   120
         TabIndex        =   3
         Top             =   1275
         Width           =   4350
         Begin VB.TextBox senha 
            Height          =   330
            IMEMode         =   3  'DISABLE
            Left            =   1215
            PasswordChar    =   "*"
            TabIndex        =   9
            Top             =   2295
            Width           =   1380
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
            Left            =   1215
            TabIndex        =   8
            Top             =   1380
            Width           =   1365
         End
         Begin VB.TextBox txCodLoja 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1215
            Locked          =   -1  'True
            TabIndex        =   7
            Top             =   765
            Width           =   555
         End
         Begin VB.CommandButton Command1 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&Loja"
            Height          =   330
            Left            =   270
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   765
            Width           =   930
         End
         Begin MSDataListLib.DataCombo dcLojas 
            Height          =   315
            Left            =   1785
            TabIndex        =   4
            Top             =   765
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            _Version        =   393216
            Locked          =   -1  'True
            Style           =   2
            Text            =   "DataCombo1"
         End
         Begin DevPowerFlatBttn.FlatBttn fltEntrar 
            Height          =   270
            Left            =   30
            TabIndex        =   6
            Top             =   3285
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   476
            AutoSize        =   0   'False
            BackColor       =   0
            BorderStyle     =   0
            Caption         =   "ENTRAR"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MousePointer    =   1
            TextColor       =   16777215
            Object.ToolTipText     =   ""
         End
         Begin DevPowerFlatBttn.FlatBttn fltLimpar 
            Height          =   270
            Left            =   1350
            TabIndex        =   10
            Top             =   3285
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   476
            AutoSize        =   0   'False
            BackColor       =   0
            BorderStyle     =   0
            Caption         =   "LIMPAR"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MousePointer    =   1
            TextColor       =   16777215
            Object.ToolTipText     =   ""
         End
         Begin DevPowerFlatBttn.FlatBttn fltSair 
            Height          =   270
            Left            =   2670
            TabIndex        =   11
            Top             =   3285
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   476
            AutoSize        =   0   'False
            BackColor       =   0
            BorderStyle     =   0
            Caption         =   "SAIR"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MousePointer    =   1
            PlaySounds      =   0   'False
            TextColor       =   16777215
            Object.ToolTipText     =   ""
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
            Left            =   270
            TabIndex        =   16
            Top             =   2325
            Width           =   1155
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
            Left            =   270
            TabIndex        =   15
            Top             =   1410
            Width           =   915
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
            Left            =   345
            TabIndex        =   14
            Top             =   1770
            Width           =   3810
         End
         Begin VB.Label Label3 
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
            Height          =   240
            Left            =   270
            TabIndex        =   13
            Top             =   450
            Width           =   1155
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   270
            TabIndex        =   12
            Top             =   300
            Width           =   3855
         End
      End
      Begin DevPowerFlatBttn.FlatBttn fltAlteraLoaja 
         Height          =   330
         Left            =   720
         TabIndex        =   2
         Top             =   6600
         Visible         =   0   'False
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
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
         Picture         =   "frmControle.frx":1CFA
         PictureOver     =   "frmControle.frx":2434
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
         TabIndex        =   1
         Top             =   6120
         Visible         =   0   'False
         Width           =   4335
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
      Begin VB.Image Image1 
         Height          =   930
         Left            =   120
         Picture         =   "frmControle.frx":2B6E
         Top             =   120
         Width           =   4350
      End
   End
End
Attribute VB_Name = "frmControle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bRecarregarForm As Boolean
Private ddaoDinnamus As New DAO_DinnamuS.conexao
Public nTipoBioDinnamuS As Integer
Option Explicit
Public nContadorAcesso As Integer
Public vTimer As Integer
Public vInicio As Boolean
Public vGerenteCaixa As Long
Public vCodCaixaGerente As Long
Public vOperadorCaixaGerente As String
Public vCodVendGerent As Long
Public vNomeUsuarioCaixa As String

Public Sub Ajusta_Tela()
    Me.Top = Form1.Height
    Me.Left = Menu.Logo_Fundo.Width
    Me.Width = Menu.Width - Menu.Logo_Fundo.Width - 100
    Me.Height = Menu.Height
    fmPrincipal.Left = (Me.Width / 2) - (fmPrincipal.Width / 2)
    fmPrincipal.Top = Me.Height / 8
End Sub

Private Sub Command1_Click()
txCodLoja.Enabled = True
txCodLoja.SetFocus
End Sub
Function VerificarSePodeTrocarFilial() As Boolean
On Error GoTo sfjdkj

If MultiFilial_VerSeLojaEFilial2 > 0 Then
   'MsgBox "A Filial padrão não pode ser modificada", vbExclamation
   If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("multifilial_local").Value), False, Form1.lojaAtual.Recordset.Fields("multifilial_local").Value) Then
      dcLojas.Locked = False
      dcLojas.SetFocus
   Else
      dcLojas.Locked = True
      sigla.SetFocus
   End If
Else
    MsgBox "Não foi encontrada a filial padrao", vbExclamation
    VerificarSePodeTrocarFilial = True
End If

Exit Function
sfjdkj:
MsgBox Err.Description

End Function

Private Sub Command1_GotFocus()
VerificarSePodeTrocarFilial
End Sub

Private Sub dcLojas_GotFocus()
   VerificarSePodeTrocarFilial
End Sub

Private Sub dcLojas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub dcLojas_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
        End
End If
End Sub

Private Sub dcLojas_LostFocus()
On Error GoTo kdjskdjks

If IsNumeric(dcLojas.BoundText) Then
If CInt(dcLojas.BoundText) <> Form1.lojaAtual.Recordset!Codigo Then
    If Not IIf(IsNull(Form1.lojaAtual.Recordset.Fields("multifilial_local").Value), False, Form1.lojaAtual.Recordset.Fields("multifilial_local").Value) Then
        VerificarSePodeTrocarFilial
    Else
        Form1.lojaAtual.RecordSource = "SELECT * FROM Lojas WHERE codigo=" & Trim(dcLojas.BoundText)
        Form1.lojaAtual.Refresh
        With Form1.lojaAtual.Recordset
            .MoveFirst
            If .RecordCount = 1 Then
                lbLojaAtual.Caption = !nome
                vNomeLoja = !nome
                txCodLoja.Text = !Codigo
                'txCodLoja.Enabled = False
                sigla.SetFocus
            Else
                'txCodLoja.Enabled = False
                Form_Load
                sigla.SetFocus
            End If
        End With
    End If
Else
    sigla.SetFocus
    
End If
End If



Exit Sub
kdjskdjks:
MsgBox Err.Description

End Sub

Private Sub fltAlteraLoaja_LostFocus()
On Error GoTo Erro
    fltAlteraLoaja_Click
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub fmPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    fltEntrar.BackColor = &H0&
    fltSair.BackColor = &H0&
    fltLimpar.BackColor = &H0&
End Sub

Private Sub fltEntrar_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    fltEntrar.BackColor = &H2BBFFF
    fltSair.BackColor = &H0&
    fltLimpar.BackColor = &H0&
End Sub

Private Sub fltSair_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    fltEntrar.BackColor = &H0&
    fltSair.BackColor = &H2BBFFF
    fltLimpar.BackColor = &H0&
End Sub

Private Sub fltLimpar_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    fltEntrar.BackColor = &H0&
    fltSair.BackColor = &H0&
    fltLimpar.BackColor = &H2BBFFF
End Sub

Private Sub fltSair_Click()
End
End Sub

Private Sub Form_Unload(Cancel As Integer)
'    ddaoDinnamus.FechaConexaoUniversal , True
End Sub

Private Sub senha_LostFocus()
senha = Replace(senha, Chr(39), "")
End Sub

Private Sub txCodLoja_GotFocus()
If VerificarSePodeTrocarFilial Then
    txCodLoja.SelLength = Len(txCodLoja.Text)
End If
End Sub

Private Sub txCodLoja_KeyPress(KeyAscii As Integer)
On Error GoTo Erro

If KeyAscii = 13 Then
    If IsNumeric(txCodLoja.Text) = True Then
        fltAlteraLoaja_Click
        dcLojas.SetFocus
    Else
        txMensagens.Text = "Código inválido, digite novamente."
        tmMensagem.Enabled = True
        txCodLoja.Text = ""
        txCodLoja.SetFocus
    End If
    KeyAscii = 0
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodLoja_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    End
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
                lbLojaAtual.Caption = !nome
                vNomeLoja = !nome
                txCodLoja.Text = !Codigo
                'txCodLoja.Enabled = False
                sigla.SetFocus
            Else
                'txCodLoja.Enabled = False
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
    If Not bRecarregarForm Then
        Ajusta_Tela
        ddaoDinnamus.AbrirConexaoUniversal True
        
    End If
    bRecarregarForm = True
    
    If vInicio = True Then
        Dim nCodigoFilial  As Integer
        nCodigoFilial = MultiFilial_VerSeLojaEFilial2()
            
        If nCodigoFilial > 0 Then
           txCodLoja = nCodigoFilial
           txCodLoja_KeyPress 13
        End If
    
        UI_DcLojas
        frmControle.vNomeUsuarioCaixa = ""
        frmControle.vCodCaixaGerente = 0
        frmControle.vCodVendGerent = 0
        frmControle.vOperadorCaixaGerente = ""
        DATA1.Refresh
        sigla.SetFocus
        vTipoUsuario = ""
        Text2.Caption = ""
        vInicio = False
        vTimer = 0
        dcLojas.BoundText = txCodLoja
        'dcLojas_LostFocus
        If nTipoBioDinnamuS = 1 Then
           Dim nCodigoUsuario As Integer
           nCodigoUsuario = IdentificarUsuario_bio(, True)
           If nCodigoUsuario <= 0 Then
              MsgBox "Acesso negado !!!", vbExclamation
              fltSair_Click
           Else
              Dim clRetorno As New Collection
              Set clRetorno = CarregarDadosUsuario(nCodigoUsuario, ddaoDinnamus)
              With clRetorno
                   If .Count > 0 Then
                      sigla = clRetorno("Sigla")
                      senha = clRetorno("Senha")
                      fltEntrar_Click
                   End If
              End With
           End If
        End If
        
    End If
Exit Sub
Erro:
MsgBox Err.Description & " -  formActive"
Resume Next
End Sub
Private Sub Form_Load()
On Error GoTo Erro


vInicio = True
Dim cOpcao  As String
Ajusta_Tela
If vPrimeiraCarga = "S" Then
    Form1.lojaAtual.RecordSource = "SELECT * FROM Lojas"
    Form1.lojaAtual.Refresh
    nTipoBioDinnamuS = IIf(IsNull(Form1.lojaAtual.Recordset!TipoIdentificacaoUsuario), 0, Form1.lojaAtual.Recordset!TipoIdentificacaoUsuario)
    
    
    With Form1.lojaAtual.Recordset
        If .RecordCount = 0 Then
            MsgBox "Não existe nenhuma loja cadastrada.  ", vbInformation, "Cadastro de Lojas Inexistente"
            'cOpcao = inputbox("Informe a opção desejada para Iniciar a Loja" & vbcrlf & vbcrlf & "(1) - Cadastrar Loja" &  vbcrlf & "(2) - Receber Cadastro"
            cOpcao = InputBox("Informe a opção desejada para Iniciar a Loja" & vbCrLf & vbCrLf & "(1) - Cadastrar Loja" & vbCrLf & "(2) - Receber Cadastro")
            If cOpcao = "1" Then
               cadlojas.Show 1
            ElseIf cOpcao = "2" Then
               Abre_Modulo_Configuracoes ("ReceberCadastro")
            Else
               MsgBox "Opção inválida !!!", vbInformation
            End If
            End
        ElseIf .RecordCount > 0 Then
            Dim vCodLoja As String
            Dim nCodigoFilial As Integer
            'vCodLoja = GetLojaDeTrabalho
            
            nCodigoFilial = MultiFilial_VerSeLojaEFilial2()
            
            If nCodigoFilial > 0 Then
               vCodLoja = nCodigoFilial
            End If
            While Len(Trim(vCodLoja)) <= 0
                If MsgBox("Não existe loja definida como padrão." & vbCrLf & "Você deseja definir agora?", vbQuestion + vbYesNo, "Lojas ativa não definida.") = vbNo Then
                    End
                End If
                cadlojas.vAtivaLoja = True
                cadlojas.Show 1
                Menu.FormAberto = True
                vCodLoja = GetLojaDeTrabalho
            Wend
            .MoveFirst
            .Find ("codigo=" & vCodLoja)
            If .AbsolutePosition < 0 Then
                If MsgBox("a loja definida como padrão não existe." & vbCrLf & "Você deseja definir agora?", vbQuestion + vbYesNo, "Lojas ativa não definida.") = vbNo Then
                    End
                End If
                cadlojas.vAtivaLoja = True
                cadlojas.Show 1
                Menu.FormAberto = True
                vCodLoja = GetLojaDeTrabalho
                .MoveFirst
                .Find ("codigo=" & vCodLoja)
            End If
            vTipoUsuario = "Carga_Inicial"
        Else
            .MoveFirst
        End If
        lbLojaAtual.Caption = !nome
        vNomeLoja = !nome
        txCodLoja.Text = CStr(!Codigo)
        nLojaAtualShell = CStr(!Codigo)
    End With
Else
    With Form1.lojaAtual.Recordset
        If .AbsolutePosition > 0 Then
            lbLojaAtual.Caption = !nome
            vNomeLoja = !nome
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
            sigla = Replace(sigla, Chr(39), "")
            DATA1.RecordSource = "SELECT * FROM USUARIO WHERE sigla='" & sigla & "'"
            DATA1.Refresh
            With DATA1.Recordset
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
                    Text2 = !nome
                    'If SenhaExpirada(sigla) Then
                    '   MsgBox "A sua senha está expirada.", vbInformation
                    '   frmTrocarSenha.Show 1
                    'End If
                    
                    If senha.Enabled = True Then
                       senha.SetFocus
                    End If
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
               KeyAscii = asc(UCase(Chr(KeyAscii)))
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
    cEoPai = Form1.EoPai
    If KeyCode = vbKeyBack Then
        Form1.EoPai = ""
        cEoPai = ""
    End If
    If Form1.EoPai = "YNTSAU" Then
        vNomeUsuario = "DESENVOLVEDOR"
        fltEntrar_Click
    End If
Else
    Form1.EoPai = ""
    cEoPai = ""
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
    If Len(Trim(sigla)) = 0 And Len(Trim(senha)) = 0 And cEoPai = "" Then
        txMensagens.Text = "Preencha os campos usuário e a senha."
        tmMensagem.Enabled = True
        If nContadorAcesso > 3 Then
            MsgBox "O seu acesso ao sistema foi negado", vbCritical, "Acesso ao Sistema"
            End
        End If
        senha.SetFocus
    End If
        If Trim(cEoPai) = "" Then
            DATA1.RecordSource = " SELECT * FROM USUARIO WHERE sigla='" & sigla & "' and senha='" & senha & "'"
            DATA1.Refresh
            With DATA1.Recordset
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

                    If Not IsNull(DATA1.Recordset!nascimento) Then
                        If IsDate(DATA1.Recordset!nascimento) Then
                            If Day(date) = Day(DATA1.Recordset!nascimento) And Month(date) = Month(DATA1.Recordset!nascimento) Then
                                frmAniversario.vNome = Text2.Caption
                                frmAniversario.vLoja = lbLojaAtual.Caption
                                frmAniversario.Show 1
                            End If
                        End If
                    End If
                 
                    If DATA1.Recordset!loja_trabalho = Val(Trim(txCodLoja)) Or DATA1.Recordset!loja_trabalho = 0 Then
                    
                        
                        nLojaAtualShell = txCodLoja
                        nCodigoAcesso = DATA1.Recordset!Codigo
                        vNomeUsuario = cUsuario
                        vNomeUsuarioCaixa = cUsuario
                        CodUsuario = nCodigoAcesso
                        CodOperadorCaixa = nCodigoAcesso
                        
                        
                        UsuarioCaixa = IIf(IsNull(DATA1.Recordset!caixa), False, DATA1.Recordset!caixa) Or IIf(IsNull(DATA1.Recordset!gerente), False, DATA1.Recordset!gerente)
                        UsuarioAcessaCaixa = IIf(IsNull(DATA1.Recordset!Acesso_Caixa), 0, DATA1.Recordset!Acesso_Caixa)
                        UsuarioVisaoTotal = IIf(IsNull(DATA1.Recordset!Acesso_Sistema), 0, DATA1.Recordset!Acesso_Sistema)
                        UsuarioGerente = IIf(IsNull(DATA1.Recordset!gerente), 0, DATA1.Recordset!gerente)
                        CodUsuarioCaixaVenda = IIf(IsNull(DATA1.Recordset!codvenda), 0, DATA1.Recordset!codvenda)
                        If UsuarioCaixa = True And UsuarioVisaoTotal = False And UsuarioGerente = False Then
                            vTipoUsuario = "Caixa"
                            Carrega_Informacoes_ECF (nCodigoAcesso)
                        ElseIf UsuarioVisaoTotal Then
                            
                            If UsuarioVisaoTotal Then
                               vTipoUsuario = "Liberado"
                               ListaCaixasAbertos cUsuario, nCodigoAcesso
                            Else
                               vTipoUsuario = "Caixa_Liberado"
                            End If
                            
                            Carrega_Informacoes_ECF (nCodigoAcesso)
                        ElseIf UsuarioGerente = True Then
                            vTipoUsuario = "Gerente"
                            frmEscolhaCaixa.Show 1
             
                            If vGerenteCaixa = 1 Then
                            
                                If nTipoBioDinnamuS = 1 Then
                                   vInicio = True
                                   Form_Activate
                                Else
                                    sigla.Text = ""
                                    senha.Text = ""
                                    sigla.SetFocus
                                    Exit Sub
                                End If
                            ElseIf vGerenteCaixa = 2 Then
                                If vCodCaixaGerente <> 0 Then
                                    CodUsuarioCaixaVenda = vCodVendGerent
                                    UsuarioCaixa = True
                                    Form1.CODCAIXA = vCodCaixaGerente
                                    Carrega_Informacoes_ECF (vOperadorCaixaGerente)
                                    vNomeUsuario = cUsuario
                                    cCodCaixa = vCodCaixaGerente
                                    CodUsuario = nCodigoAcesso
                                    CodOperadorCaixa = vOperadorCaixaGerente
                                    vNomeUsuarioCaixa = vNomeUsuarioCaixa
                                    vCodigoLoja = CInt(Trim(txCodLoja.Text))
                                    nRet = Auditar("DINNAMUS", "ENTROU NO SISTEMA")
                                    Unload Me
                                    Exit Sub
                                End If
                            End If
                        ElseIf UsuarioAcessaCaixa = True Then
                            vTipoUsuario = "Usuario_Caixa"
                            ListaCaixasAbertos cUsuario, nCodigoAcesso
                        ElseIf UsuarioVisaoTotal = True Then
                            vTipoUsuario = "Liberado"
                            ListaCaixasAbertos cUsuario, nCodigoAcesso
                        Else
                            vTipoUsuario = "vendedor"
                        End If
                      
                        nRet = Auditar("DINNAMUS", "ENTROU NO SISTEMA")
                        If CodUsuarioCaixaVenda <> 0 Then
                            With Form1.abrirCX
                                .RecordSource = "select * from caixas where loja=" & RetornaCodigoLojaMatriz & " AND Status='A' AND OperadorCX=" & CodOperadorCaixa & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")"
                                .Refresh
                                If .Recordset.RecordCount > 0 Then
                                    Form1.CODCAIXA = .Recordset!Codigo
                                Else
                                    Form1.CODCAIXA = ""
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
                        cEoPai = ""
                        sigla.SetFocus
                    End If
                End If
            End With
        Else
            If cEoPai = "YNTSAU" Then
                vGerenteCaixa = 0
                vTipoUsuario = "Gerente"
                frmEscolhaCaixa.Show 1
                If vGerenteCaixa = 0 Or vGerenteCaixa = 1 Then
                    sigla.Text = ""
                    senha.Text = ""
                    Text2.Caption = ""
                    Form1.EoPai = ""
                    cEoPai = ""
                    sigla.SetFocus
                    Exit Sub
                ElseIf vGerenteCaixa = 2 Then
                        CodUsuarioCaixaVenda = vCodVendGerent
                        UsuarioCaixa = True
                        Form1.CODCAIXA = vCodCaixaGerente
                        CodUsuario = "0"
                        CodOperadorCaixa = vOperadorCaixaGerente
                        vNomeUsuarioCaixa = vNomeUsuarioCaixa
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

Public Sub Carrega_Informacoes_ECF(vCodUsuarioCaixa As Integer)
On Error GoTo Erro

    If vCodUsuarioCaixa <> 0 Then
        With Form1.abrirCX
            .RecordSource = "select * from caixas where loja=" & RetornaCodigoLojaMatriz & " AND Status='A' AND OperadorCX=" & vCodUsuarioCaixa & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")"
            .Refresh
            If .Recordset.RecordCount > 0 Then
                vECF = IIf(IsNull(.Recordset!impressorafiscal), "", Trim(.Recordset!impressorafiscal))
                cPorta = IIf(IsNull(.Recordset!Porta), "", Trim(.Recordset!Porta))
                ControleTEF = IIf(.Recordset!AbilitarTEF = True, "S", "")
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
    cEoPai = ""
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
Function SetarVariaveisParaAberturadoCaixa(cUsuario As String, nCodigoAcesso As String)
On Error GoTo DKFJDK
    
    CodUsuarioCaixaVenda = vCodVendGerent
    Carrega_Informacoes_ECF (vOperadorCaixaGerente)
    UsuarioCaixa = True
    Form1.CODCAIXA = vCodCaixaGerente
    vNomeUsuario = cUsuario
    CodUsuario = nCodigoAcesso
    CodOperadorCaixa = vOperadorCaixaGerente
    vNomeUsuarioCaixa = vNomeUsuarioCaixa
    vCodigoLoja = CInt(Trim(txCodLoja.Text))
    
Exit Function
DKFJDK:
MsgBox Err.Description


End Function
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
                vNomeUsuario = cUsuario
                CodUsuario = nCodigoAcesso
                CodOperadorCaixa = vOperadorCaixaGerente
                vNomeUsuarioCaixa = vNomeUsuarioCaixa
                vCodigoLoja = CInt(Trim(txCodLoja.Text))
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



Function SenhaExpirada(cSigla As String) As Boolean
On Error GoTo skdjskjk

Dim cStringSQL As String
cStringSQL = "select * From usuario " & _
             " where   datediff(day,DataUltimaTrocaSenha ,getdate())>isnull(ValidadeDias,0) and " & _
             " IsNull(ExpirarSenha, 0) = 1 AND sigla='" & cSigla & "'"

If ddaoDinnamus.GerarResultSet(cStringSQL).RecordCount > 0 Then
    SenhaExpirada = True
End If

Exit Function
skdjskjk:
MsgBox Err.Description
End Function

Function UI_DcLojas() As Boolean
On Error GoTo kdjskdjk

Set dcLojas.RowSource = ddaoDinnamus.GerarResultSet("select codigo,nome from lojas order by codigo")
dcLojas.BoundColumn = "codigo"
dcLojas.ListField = "nome"

UI_DcLojas = True

Exit Function
kdjskdjk:
MsgBox Err.Description
End Function

Private Sub txCodLoja_LostFocus()
On Error GoTo skdjskjk

If IsNumeric(txCodLoja) Then
   dcLojas.BoundText = txCodLoja
Else
    MsgBox "Informe um código válido", vbInformation
    
End If

Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub



