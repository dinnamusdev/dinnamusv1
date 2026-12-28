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



Public Sub Ajusta_Tela()
On Error GoTo Erro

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
Erro:
MsgBox Err.Description, vbExclamation, "DinnamuS"
Resume Next
End Sub



Private Sub Barra_Logo_DblClick()
    SobreODinnamuS.Show 1
End Sub

Private Sub Barra_Logo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Barra_Logo.MousePointer = 99
End Sub

Private Sub cmdTRX_Click()

End Sub

Private Sub CODCAIXA_Change()
cCodCaixa = CODCAIXA
End Sub

Private Sub EOPAI_Change()
cEoPai = EoPai
End Sub

Private Sub Form_Activate()
On Error GoTo sdskj

        DataDoAcesso = date
        
        Form1.Visible = False
        If Not Licenca_ValidarLicenca Then
            End
        End If
        Form1.Visible = True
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
               vTipoUsuario = "volta_da_cotacao"
               Menu.Show 1
            End If
        End If
        
        
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub
Function ValidarLicenca() As Boolean
On Error GoTo ssksal

    If Not Licenca_ValidarInstalacao Then
       MsgBox Licenca_MensgemErro, vbExclamation, "LICENÇA APLICAÇÃO"
       End
    Else
    
    End If

Exit Function
ssksal:
MsgBox Err.Description
End Function

Private Sub Form_Load()
On Error GoTo sjksdjk
    
    cBancoDinnamus = ""
    nLojaAtualBancoDinnamus = 0
    If Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServidorCentral")) = "1" Then
       frmEscolhaBancoPrincipal.Show 1
       If Len(Trim(cBancoDinnamus)) = 0 Then
          MsgBox "Não foi especificado um banco de dados. ", vbInformation
          End
       Else
          SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "BANCO", cBancoDinnamus
       End If
    End If
    
    frmCarrConfig.Show 1

    lojaAtual.Refresh
    PortaAberta = "N"
    vVendedorAcesso = 0
    vCaixaAcesso = 0
    vPrimeiraCarga = "S"
    
    'retirar esse bloco depois
    bInstalacaoValida = True
    
    
    
    If Not bInstalacaoValida Then
        If Not VerSeAInstalacaoEValida() Then
              MsgBox "INSTALÇÃO DO DINNAMUS NÃO HABILITADA." & vbCrLf & "Inicie o processo de validação do sistema.", vbCritical, "Instalçao não autorizazda."
              Me.Visible = False
              frmConfig.Show 1
              End
           End If
    End If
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
            If MsgBox("Foi verificado que as Configurações Regionais de seu computador encontram-se fora do padrão do sistema. Você deseja que o sistema ajuste estas configurações?", vbInformation + vbYesNo, "Automação - DinnamuS") = vbYes Then
                nRet = Set_AgrupamentoDinheiro(",")
                nRet = Set_AgrupamentoNumero(",")
                nRet = Set_DigitoDinheiro(".")
                nRet = Set_DigitoNumero(".")
                nRet = Set_FormatoData("dd/MM/yy")
            End If
       End If
       texto.Visible = False
       Menu.lbAbertura.Visible = False
       frmControle.Show 1
    End If
Exit Sub
djkdfjkdf:
MsgBox Err.Description
Resume Next
End Sub

Function VerPermissao(nIndice As Integer) As Integer
           cUsuario = frmControle.Data1.Recordset!sigla
           Permissoes.Recordset.MoveFirst
           Permissoes.Recordset.Find ("codusuario='" & cUsuario & "' and codmodulo='" & nIndice & "'")
           If Not Permissoes.Recordset.EOF Then
              VerPermissao = 1
           Else
              MsgBox "Usuário não tem permissão de acesso a este modulo", vbInformation
              VerPermissao = 0
           End If
End Function

Public Function Verivica_Status_Caixa(Cod_ObjCaixa As Integer, Cod_Loja As Integer, Nome_Formulario As String) As Boolean
On Error GoTo Erro
'VerificaAcesso
'***************NOVO CODIGO PARA VERIFICAR A SE O CAIXA ESTA ABERTO
If Cod_ObjCaixa = 0 Then
'= "select * from caixas where loja=" & IIf(IsNull(Form1.lojaAtual.Recordset!codigolojamatriz), Form1.lojaAtual.Recordset!codigo, Form1.lojaAtual.Recordset!codigolojamatriz) & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!codigo & ")"

    abrirCX.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")"
    abrirCX.Refresh
Else
    abrirCX.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")" & " and codigo=" & Cod_ObjCaixa
    abrirCX.Refresh
End If
If abrirCX.Recordset.RecordCount = 0 Then
    If Nome_Formulario <> "abrircaixa" Then
        Verivica_Status_Caixa = False
    Else
        Verivica_Status_Caixa = True
    End If
    Exit Function
Else
    '*************** CODIGO PARA VERIFICAR A SE O OBJETOCAIXA INFORMADO ESTA ABERTO
    If abrirCX.Recordset!OperadorCX = CodUsuario Then
        If Form1.CODCAIXA = "" Then
           Form1.CODCAIXA = abrirCX.Recordset!Codigo
           Cod_ObjCaixa = abrirCX.Recordset!Codigo
        End If
    End If
    
    If Cod_ObjCaixa = 0 And Nome_Formulario = "Cotação" Then
        Verivica_Status_Caixa = True
        vECF = IIf(IsNull(abrirCX.Recordset!impressorafiscal), "", Trim(abrirCX.Recordset!impressorafiscal))
        Exit Function
    Else
        abrirCX.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' and loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")" & IIf(Cod_ObjCaixa = 0, "", " AND codigo = " & Cod_ObjCaixa)
        abrirCX.Refresh
        If abrirCX.Recordset.RecordCount = 0 Then
            Verivica_Status_Caixa = False
            Exit Function
        Else
            vECF = abrirCX.Recordset!impressorafiscal
            cPorta = abrirCX.Recordset!Porta
            ControleTEF = IIf(abrirCX.Recordset!AbilitarTEF = True, "S", "")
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
abrirCX.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND OperadorCX=" & Cod_Operadorcaixa & " AND loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")"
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

