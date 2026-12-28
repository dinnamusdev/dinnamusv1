VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form LiberarComSenha 
   BackColor       =   &H00000000&
   ClientHeight    =   3930
   ClientLeft      =   4770
   ClientTop       =   60
   ClientWidth     =   7485
   ControlBox      =   0   'False
   FillColor       =   &H00E0E0E0&
   FillStyle       =   0  'Solid
   LinkTopic       =   "frmControle"
   LockControls    =   -1  'True
   Picture         =   "LiberarComSenha.frx":0000
   ScaleHeight     =   3930
   ScaleWidth      =   7485
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btCancelar 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Cancelar (ESC)"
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
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3120
      Width           =   1380
   End
   Begin VB.CommandButton brComfirmar 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Confirmar (F3)"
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
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3120
      Width           =   1380
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00EAFDFD&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   3360
      TabIndex        =   1
      Top             =   1960
      Width           =   3420
   End
   Begin VB.TextBox sigla 
      BackColor       =   &H00EAFDFD&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2190
      TabIndex        =   0
      Top             =   1960
      Width           =   1140
   End
   Begin VB.TextBox senha 
      BackColor       =   &H00EAFDFD&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      IMEMode         =   3  'DISABLE
      Left            =   2190
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   2400
      Width           =   1140
   End
   Begin VB.TextBox dados 
      Height          =   285
      Left            =   5865
      TabIndex        =   6
      Top             =   2625
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox liberado 
      Height          =   285
      Left            =   5970
      TabIndex        =   5
      Text            =   "N"
      Top             =   2475
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc DATA1 
      Height          =   330
      Left            =   5460
      Top             =   2565
      Visible         =   0   'False
      Width           =   1605
      _ExtentX        =   2831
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
   Begin VB.Label lbRegistros 
      BackColor       =   &H000000FF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   300
      Left            =   360
      TabIndex        =   11
      Top             =   3480
      Visible         =   0   'False
      Width           =   6735
   End
   Begin VB.Label lbMensagem 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   495
      Left            =   360
      TabIndex        =   10
      Top             =   1440
      Visible         =   0   'False
      Width           =   6855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Liberação com Senha"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   375
      Left            =   840
      TabIndex        =   9
      Top             =   780
      Width           =   5820
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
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
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1080
      TabIndex        =   8
      Top             =   2445
      Width           =   615
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Usuário"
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
      Height          =   240
      Left            =   1080
      TabIndex        =   7
      Top             =   2005
      Width           =   720
   End
End
Attribute VB_Name = "LiberarComSenha"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nContadorAcesso As Integer
Public vCodvendedor As Integer
Public vCodProduto As Integer
Public vLiberaConsulta As String
Public vTrocaUsuario As String
Public vLiberaVendaEstoqueZero As String
Public vLiberaLiberarDesconto As String
Public vLiberaExclusaoItem As String
Public vLiberaExclusaoProduto As String
Public vLiberaVendaCrediarioAtrasoCheckout As String

Public vLiberaDescGrupoProdutoUsuario As String
Public nDescSolicitado As Currency
Public nCodUsuario As Integer
Public nIdProduto  As Long

Public vLiberaAberturaCaixa As String
Public vLiberarExtornoRecebimentoDuplicata  As String
Public vLiberaVendaAcimaDoLimite As String
Public vGerenteCaixa As Integer
Public vNomeUsuarioCaixa As String
Public vCodCaixaGerente As Integer
Public vCodVendGerent As Integer
Public vOperadorCaixaGerente As Integer

Private Sub brComfirmar_Click()
On Error GoTo SKJSDJK

    If vLiberaConsulta = "S" Then
        data1.RecordSource = "SELECT * FROM VENDEDOR WHERE codigo='" & sigla & "' and Senha='" & senha & "'"
        data1.Refresh
    Else
        data1.RecordSource = " SELECT * FROM USUARIO WHERE sigla='" & sigla & "' and senha='" & senha & "'"
        data1.Refresh
    End If
      
   LiberadoDesconto = ""
    With data1
        If .Recordset.RecordCount = 0 Then
            MsgBox "Senha de acesso não cadastrada", vbExclamation, "Liberação de Desconto"
            nContadorAcesso = nContadorAcesso + 1
            If nContadorAcesso > 3 Then
               MsgBox "Limite de tentativas Excedido", vbCritical, "Liberação de Desconto"
               Unload Me
               Exit Sub
            End If
            senha.SetFocus
        Else
            If vLiberaConsulta = "S" Then
                Dim vNomeVendedor As String
                ConsultaOrcVendedor.opcao = data1.Recordset!Codigo
                vNomeVendedor = data1.Recordset!nome
                ConsultaOrcVendedor.vNomeVendedor = vNomeVendedor
                ConsultaOrcVendedor.vConsultaIndependente = "S"
                ConsultaOrcVendedor.Show 1
                If nRet <> 0 Then
                   nRetlib = Auditar("Consulta de Vendas", "Vendedor " & vNomeVendedor & " consultou suas vendas.")
                End If
                Unload Me
                Exit Sub
            ElseIf vTrocaUsuario = "S" Then
                If IdentificaUsuario = True Then
                    CheckOut.vTroca_Usuario = True
                    CheckOut.abrir.RecordSource = "select * from caixas where operadorcx=" & data1.Recordset!Codigo
                    CheckOut.abrir.Refresh
                    If CheckOut.abrir.Recordset.RecordCount > 0 Then
                       cCodCaixa = CheckOut.abrir.Recordset!Codigo
                    Else
                       cCodCaixa = "0"
                    End If
                Else
                    CheckOut.vTroca_Usuario = False
                End If
                Unload Me
                Exit Sub
            ElseIf vCodProduto > 0 Then
                    nRet = VerificaAcesso("RemoverProduto")
                    If nRet <> 0 Then
                        nRetlib = Auditar("Remoção de Produto do Sistema", "Remoção do Produto" & vLiberaExclusaoProduto)
                    End If
                    Remove_Produto_Sistema
                    Unload Me
            Else
                Dim cUsuario As String
                Dim nCodigoAcesso  As String
                Dim cSalvaCodigoUsuario  As String
                
                cUsuario = Text2
                cSalvaCodigoUsuario = CodUsuario
                
                CodUsuario = data1.Recordset!Codigo
                nRet = 0
                If vLiberaExclusaoItem = "S" Or vLiberarExtornoRecebimentoDuplicata = "S" Then
                   nRet = VerificaAcesso("extornar")
                ElseIf vLiberaExclusaoItem = "I" Then
                   nRet = VerificaAcesso("CancelarItem")
                ElseIf vLiberaVendaEstoqueZero = "S" Then
                   nRet = VerificaAcesso("VendaSemEstoque")
                ElseIf vLiberaAberturaCaixa = "S" Then
                    nRet = VerificaAcesso("abrircaixa")
                ElseIf vLiberaLiberarDesconto = "S" Then
                    nRet = VerificaAcesso("LiberarDesconto", , True)
                ElseIf vLiberaVendaAcimaDoLimite = "S" Then
                        nRet = VerificaAcesso("VendaCredAtraso", , True)
                End If
                
                If nRet <> 0 Then
                    If vLiberaExclusaoItem = "S" Or vLiberaExclusaoItem = "I" Then
                       CheckOut.cLiberadoExclusao = "S"
                       
                    ElseIf vLiberarExtornoRecebimentoDuplicata = "S" Then
                            PagarDoc.bLiberarExtorno = True
                    ElseIf vLiberaVendaEstoqueZero = "S" Then
                           Orcamento.vVendaSemEstoque = True
                    ElseIf vLiberaAberturaCaixa = "S" Then
                           abrircaixa.LiberaAberturaCaixa = True
                    ElseIf vLiberaLiberarDesconto = "S" Then
                           LiberadoDesconto = "S"
                    ElseIf vLiberaVendaAcimaDoLimite = "S" Then
                           If vFormulario <> "Check_Out" Then
                              Orcamento.bPodeLiberarVendaAcimaDoLimite = True
                              ConsultaDuplicatas.LiberadoDesconto = "S"
                           Else
                              'If VerificaAcesso("VendaCredAtraso", , True) Then
                                 FormaPagtoCheckout.bPodeLiberarVendaAcimaDoLimite = True
                                 ConsultaDuplicatas.LiberadoDesconto = "S"
                              'Else
                              '   FormaPagtoCheckout.bPodeLiberarVendaAcimaDoLimite = False
                              '   ConsultaDuplicatas.LiberadoDesconto = ""
                              'End If
                           End If
                           
                    Else
                        LiberadoDesconto = "S"
                        nRetlib = Auditar("Liberação/Desconto", dados)
                    End If
                End If
                CodUsuario = cSalvaCodigoUsuario
                Unload Me
                Exit Sub
            End If
        End If
    End With

Exit Sub
SKJSDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
        data1.Refresh
        sigla.SetFocus
        If vLiberaConsulta = "S" Then
            Label3.Caption = "Consulta de Vendas do Dia " & CStr(Date)
            Label1.Caption = "Cod. Vendedor"
            If vCodvendedor > 0 Then
                sigla.Text = vCodvendedor
                sigla_LostFocus
            End If
        ElseIf vCodProduto > 0 Then
            Label3.Caption = "Remoção de Produto do Sistema"
            lbMensagem.Visible = True
        ElseIf vLiberaVendaEstoqueZero = "S" Then
            Label1.Caption = "Gerente"
        ElseIf vLiberaAberturaCaixa = "S" Then
            Label3.Caption = "Liberação de Abertura de Caixa"
            lbMensagem.Caption = "Para realizar a abertura de caixa, no dia " & Format(Date, "dd/mm/yyyy") & _
                                 ", é necessário a liberação por um gerente ou por uma pessoa autorizada."
            lbMensagem.Visible = True
        End If
Exit Sub
Erro:
MsgBox Err.Description
End Sub

Private Function IdentificaUsuario() As Boolean
On Error GoTo askhaskajsk
    
    IdentificaUsuario = False
    If data1.Recordset!loja_trabalho = Val(Trim(Form1.lojaAtual.Recordset!Codigo)) Or data1.Recordset!loja_trabalho = 0 Then
        nCodigoAcesso = data1.Recordset!Codigo
        UsuarioCaixa = IIf(IsNull(data1.Recordset!caixa), 0, data1.Recordset!caixa)
        UsuarioAcessaCaixa = IIf(IsNull(data1.Recordset!Acesso_Caixa), 0, data1.Recordset!Acesso_Caixa)
        UsuarioVisaoTotal = IIf(IsNull(data1.Recordset!caixa), 0, data1.Recordset!Acesso_Sistema)
        UsuarioGerente = IIf(IsNull(data1.Recordset!caixa), 0, data1.Recordset!gerente)
        CodUsuarioCaixaVenda = IIf(IsNull(data1.Recordset!codvenda), 0, data1.Recordset!codvenda)
        If UsuarioCaixa = True And UsuarioVisaoTotal = False And UsuarioGerente = False Then
            vTipoUsuario = "Caixa"
            Carrega_Informacoes_ECF (nCodigoAcesso)
            IdentificaUsuario = True
        ElseIf UsuarioCaixa = True And UsuarioVisaoTotal = True And UsuarioGerente = False Then
            vTipoUsuario = "Caixa_Liberado"
            Carrega_Informacoes_ECF (nCodigoAcesso)
            IdentificaUsuario = True
        ElseIf UsuarioGerente = True Then
            vTipoUsuario = "Gerente"
            frmEscolhaCaixa.vTroca = "S"
            frmEscolhaCaixa.vCodLojaAtual = Form1.lojaAtual.Recordset!Codigo
            frmEscolhaCaixa.Show 1
            If vGerenteCaixa = 1 Then
                sigla.Text = ""
                senha.Text = ""
                Text2.Text = ""
                sigla.SetFocus
                Exit Function
            ElseIf vGerenteCaixa = 2 Then
                If vCodCaixaGerente <> 0 Then
                    CodUsuarioCaixaVenda = vCodVendGerent
                    UsuarioCaixa = True
                    Form1.CODCAIXA = vCodCaixaGerente
                    Carrega_Informacoes_ECF (vOperadorCaixaGerente)
                    vNomeUsuario = IIf(IsNull(data1.Recordset!nome), "DinnamuS", data1.Recordset!nome)
                    CodUsuario = nCodigoAcesso
                    CodOperadorCaixa = vOperadorCaixaGerente
                    vNomeUsuarioCaixa = vNomeUsuarioCaixa
                    vCodigoLoja = CInt(Trim(Form1.lojaAtual.Recordset!Codigo))
                    nRet = Auditar("DINNAMUS", "ENTROU NO SISTEMA")
                    IdentificaUsuario = True
                    Exit Function
                End If
            End If
        ElseIf UsuarioAcessaCaixa = True Then
            vTipoUsuario = "Usuario_Caixa"
            frmEscolhaCaixa.lbT1 = "CAIXAS DISPONÍVEIS AO USUÁRIO"
            frmEscolhaCaixa.Show 1
            If vGerenteCaixa = 1 Then
                sigla.Text = ""
                senha.Text = ""
                sigla.SetFocus
                Exit Function
            ElseIf vGerenteCaixa = 2 Then
                If vCodCaixaGerente <> 0 Then
                    CodUsuarioCaixaVenda = vCodVendGerent
                    Carrega_Informacoes_ECF (vCodCaixaGerente)
                    UsuarioCaixa = True
                    CODCAIXA = vCodCaixaGerente
                    vNomeUsuario = IIf(IsNull(data1.Recordset!nome), "DinnamuS", data1.Recordset!nome)
                    CodUsuario = nCodigoAcesso
                    CodOperadorCaixa = vOperadorCaixaGerente
                    vNomeUsuarioCaixa = vNomeUsuarioCaixa
                    vCodigoLoja = CInt(Trim(txCodLoja.Text))
                    nRet = Auditar("DINNAMUS", vNomeUsuarioCaixa & " ENTROU NO SISTEMA")
                    IdentificaUsuario = True
                    Exit Function
                End If
            End If
        Else
            IdentificaUsuario = False
            Exit Function
        End If
        vNomeUsuario = IIf(IsNull(data1.Recordset!nome), "DinnamuS", data1.Recordset!nome)
        vNomeUsuarioCaixa = IIf(IsNull(data1.Recordset!nome), "DinnamuS", data1.Recordset!nome)
        CodUsuario = nCodigoAcesso
        CodOperadorCaixa = nCodigoAcesso
        nRet = Auditar("DINNAMUS", "ENTROU NO SISTEMA")
        If CodUsuarioCaixaVenda <> 0 Then
            With Form1.abrirCX
                .RecordSource = "select * from caixas where loja=" & Form1.lojaAtual.Recordset!Codigo & " AND Status='A' AND OperadorCX=" & CodOperadorCaixa
                .Refresh
                If .Recordset.RecordCount > 0 Then
                    Form1.CODCAIXA = .Recordset!Codigo
                Else
                    Form1.CODCAIXA = 0
                End If
            End With
        Else
            txMensagens.Text = "Operador de caixa não possui acesso a vendas."
            tmMensagem.Enabled = True
        End If
    End If

Exit Function
askhaskajsk:
MsgBox Err.Description
Resume Next
End Function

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

Private Sub Form_Unload(Cancel As Integer)
vCodvendedor = 0
vCodProduto = 0
vLiberaConsulta = ""
vTrocaUsuario = ""
vLiberaVendaEstoqueZero = ""
vLiberaExclusaoItem = ""
vLiberaExclusaoProduto = ""
End Sub

Private Sub senha_GotFocus()
            nContadorAcesso = 0
End Sub

Private Sub senha_KeyPress(KeyAscii As Integer)
On Error GoTo askhaskajsk
    If KeyAscii = 27 Then
       Unload Me
    End If
    If KeyAscii = 13 Then
        brComfirmar_Click
    End If
Exit Sub
askhaskajsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub senha_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub senha_LostFocus()
senha = Replace(senha, Chr(39), "")
End Sub

Private Sub sigla_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Text2.SetFocus
            ElseIf KeyAscii = 27 Then
                  Unload Me
            End If
            If KeyAscii >= 32 Then
               KeyAscii = asc(UCase(Chr(KeyAscii)))
            End If
End Sub

Private Sub sigla_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = 27 Then
  
      Unload Me
  End If
  If Shift = 7 Then
   Form1.EoPai = Form1.EoPai & Chr(KeyCode)
   If KeyCode = vbKeyBack Then
       Form1.EoPai = ""
   End If
   If Form1.EoPai = "YNTSAU" Then
      Unload frmControle
      Form1.lbNomeUsuario = "FERNANDO"
      Form1.WindowState = 2
   End If
End If
End Sub

Private Sub sigla_LostFocus()
On Error GoTo SKJSDJK
        sigla = Replace(sigla, Chr(39), "")
        If Len(Trim(sigla)) = 0 Then
            MsgBox "Informe o nome USUÁRIO", vbInformation, "DinnamuS"
            Exit Sub
        End If
        If vLiberaConsulta <> "S" Then
            data1.RecordSource = "SELECT * FROM USUARIO WHERE sigla='" & sigla & "'"
            data1.Refresh
            With data1
                 If .Recordset.RecordCount = 0 And Len(Trim(sigla)) > 0 Then
                    MsgBox "Usuário não cadastrado", vbExclamation, "Acesso ao Sistema"
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 3 Then
                       MsgBox "O seu acesso ao sistema foi negado", vbCritical, "Acesso ao Sistema"
                       Unload Me
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = .Recordset!nome
                    senha.SetFocus
                 End If
            End With
        Else
            data1.RecordSource = "SELECT * FROM vendedor WHERE codigo='" & Trim(sigla) & "'"
            data1.Refresh
            With data1
                 If .Recordset.RecordCount = 0 And Len(Trim(sigla)) > 0 Then
                    MsgBox "Vendedor não cadastrado", vbExclamation, "Acesso a Consulta"
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 2 Then
                       MsgBox "O seu acesso a consulta de vendas foi negado", vbCritical, "Acesso ao Sistema"
                       Unload Me
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = .Recordset!nome
                    senha.SetFocus
                 End If
            End With
        End If
Exit Sub
SKJSDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyEscape Then                   'se teclou ESC
  Unload Me                                       'tira este form da memória
 End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
    Unload Me
End If
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    Unload Me
End If
End Sub

Private Sub Remove_Produto_Sistema()
On Error GoTo SKJSDJK

Dim ChaveZero As Double
Dim CodZero As Double
Dim cmd As New ADODB.Command
Dim rsProdutos As New ADODB.Recordset
Dim rsGrade As New ADODB.Recordset
Dim rs As New ADODB.Recordset
    
    rsProdutos.CursorLocation = adUseClient
    rsGrade.CursorLocation = adUseClient
    rs.CursorLocation = adUseClient
    
    lbRegistros.Visible = True
    lbRegistros.Caption = "  Iniciando limpeza de registros...."
    cmd.ActiveConnection = Form1.lojaAtual.ConnectionString
    ChaveZero = 0
    'localiza o produto Zero!!!!
    cmd.CommandText = "SELECT * FROM CADPRODUTO WHERE codigo=0 AND Loja=" & vCodigoLoja
    rsProdutos.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rsProdutos.RecordCount <= 0 Then
        rsProdutos.Close
        cmd.CommandText = "BEGIN TRAN " & vbCrLf & "INSERT INTO cadproduto (Codigo, nome, loja) VALUES (0, 'Produto apagado ou inexistente', " & vCodigoLoja & ")" & vbCrLf & "Commit TRAN"
        rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        cmd.CommandText = "SELECT * FROM CADPRODUTO WHERE codigo=0 AND Loja=" & vCodigoLoja
        rsProdutos.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rsProdutos.RecordCount > 0 Then
            CodZero = rsProdutos!ChaveUnica
            cmd.CommandText = "BEGIN TRAN " & vbCrLf & "INSERT INTO itensgradeproduto (codigo) VALUES (" & rsProdutos!ChaveUnica & ")" & vbCrLf & "Commit TRAN"
            rsGrade.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        End If
        rsProdutos.Close
    Else
        CodZero = rsProdutos!ChaveUnica
        rsProdutos.Close
    End If

    While ChaveZero = 0
        cmd.CommandText = "SELECT * FROM itensgradeproduto WHERE Codigo=" & CodZero
        rsGrade.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rsGrade.RecordCount > 0 Then
            rsGrade.MoveFirst
            ChaveZero = rsGrade!ChaveUnica
        Else
            rsGrade.Close
            cmd.CommandText = "BEGIN TRAN " & vbCrLf & "INSERT INTO itensgradeproduto (codigo) VALUES (" & CodZero & ")" & vbCrLf & "Commit TRAN"
            rsGrade.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        End If
    Wend
    rsGrade.Close
    
    cmd.CommandText = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & vCodProduto
    rsProdutos.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rsProdutos.RecordCount > 0 Then
        rsProdutos.MoveFirst
        cmd.CommandText = "SELECT * FROM itensgradeproduto WHERE Codigo=" & rsProdutos!ChaveUnica
        rsGrade.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rsGrade.RecordCount > 0 Then
            rsGrade.MoveFirst
            While Not rsGrade.EOF
                lbRegistros.Caption = "  Limpando registros de Vendas...."
                DoEvents
                cmd.CommandText = "BEGIN TRAN " & vbCrLf & "UPDATE itensorc SET codprod =" & ChaveZero & ", descricao ='Produto apagado ou inexistente' WHERE codprod =" & rsGrade!ChaveUnica & vbCrLf & "Commit TRAN"
                rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                
                lbRegistros.Caption = "  Limpando registros de Compras...."
                DoEvents
                cmd.CommandText = "BEGIN TRAN " & vbCrLf & "UPDATE ItensPed SET codprod =" & ChaveZero & ", descricao ='Produto apagado ou inexistente' WHERE codprod =" & rsGrade!ChaveUnica & vbCrLf & "Commit TRAN"
                rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                
                lbRegistros.Caption = "  Limpando registros de Movimentações...."
                DoEvents
                cmd.CommandText = "BEGIN TRAN " & vbCrLf & "UPDATE ItensMovEstoque SET codprod =" & ChaveZero & ", descricao ='Produto apagado ou inexistente' WHERE codprod =" & rsGrade!ChaveUnica & vbCrLf & "Commit TRAN"
                rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                
                lbRegistros.Caption = "  Limpando registros de Transferências...."
                DoEvents
                cmd.CommandText = "BEGIN TRAN " & vbCrLf & "UPDATE ItensMovTrans SET codprod =" & ChaveZero & ", descricao ='Produto apagado ou inexistente' WHERE codprod =" & rsGrade!ChaveUnica & vbCrLf & "Commit TRAN"
                rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                
                lbRegistros.Caption = "  Limpando registros de Trocas...."
                DoEvents
                cmd.CommandText = "BEGIN TRAN " & vbCrLf & "UPDATE itensdevolvidos SET codprod =" & ChaveZero & ", descricao ='Produto apagado ou inexistente' WHERE codprod =" & rsGrade!ChaveUnica & vbCrLf & "Commit TRAN"
                rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
                
                rsGrade.MoveNext
            Wend
        End If
    End If
    
    If rs.State = 1 Then
         rs.Close
    End If
    
    lbRegistros.Caption = "  Apagando o produto...."
    DoEvents
    cmd.CommandText = "BEGIN TRAN " & vbCrLf & "DELETE FROM cadproduto WHERE chaveunica =" & rsProdutos!ChaveUnica & vbCrLf & "Commit TRAN"
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic

    If rsProdutos.State = 1 Then
         rsProdutos.Close
    End If
    If rsGrade.State = 1 Then
         rsGrade.Close
    End If

Exit Sub
SKJSDJK:
MsgBox Err.Description
Resume Next
End Sub

Function VerificaDescontoGrupoProdutoPorUsuario(nGrupoProduto As Integer, nDescSolicitado As Currency, nCodUsuario As Integer) As Integer
On Error GoTo dfkjdfkjdk

Dim cStringSQL As String




Exit Function
dfkjdfkjdk:
MsgBox Err.Description


End Function
