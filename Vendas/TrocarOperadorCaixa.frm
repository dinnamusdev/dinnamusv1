VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form TrocarOperadorCaixa 
   Caption         =   "Trocar Operador Caixa"
   ClientHeight    =   4065
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5445
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4065
   ScaleWidth      =   5445
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Dados da Troca do Operador de Caixa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3900
      Left            =   105
      TabIndex        =   4
      Top             =   105
      Width           =   5265
      Begin VB.Frame Frame2 
         Caption         =   "Operador Alvo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1515
         Left            =   180
         TabIndex        =   8
         Top             =   2145
         Width           =   4875
         Begin VB.CommandButton cmdTrocar 
            Caption         =   "&Trocar Operador"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   2610
            TabIndex        =   3
            Top             =   885
            Width           =   2160
         End
         Begin VB.TextBox txtSenha 
            Appearance      =   0  'Flat
            Height          =   360
            IMEMode         =   3  'DISABLE
            Left            =   990
            PasswordChar    =   "#"
            TabIndex        =   2
            Top             =   915
            Width           =   1470
         End
         Begin VB.TextBox txtLogin 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   990
            TabIndex        =   1
            Top             =   375
            Width           =   1095
         End
         Begin VB.Label Label5 
            Caption         =   "Senha"
            Height          =   255
            Left            =   270
            TabIndex        =   11
            Top             =   945
            Width           =   795
         End
         Begin VB.Label lblNomeOperadorCaixa 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   360
            Left            =   2115
            TabIndex        =   10
            Top             =   375
            Width           =   2670
         End
         Begin VB.Label Label3 
            Caption         =   "Usuário"
            Height          =   255
            Left            =   255
            TabIndex        =   9
            Top             =   450
            Width           =   795
         End
      End
      Begin MSDataListLib.DataCombo dcCaixasAbertos 
         Height          =   315
         Left            =   225
         TabIndex        =   0
         Top             =   1575
         Width           =   4725
         _ExtentX        =   8334
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
      End
      Begin VB.Label Label2 
         Caption         =   "Operador Atual"
         Height          =   285
         Left            =   240
         TabIndex        =   7
         Top             =   420
         Width           =   2205
      End
      Begin VB.Label lblNomeOperador 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   390
         Left            =   210
         TabIndex        =   6
         Top             =   720
         Width           =   4785
      End
      Begin VB.Label Label1 
         Caption         =   "Caixas Abertos pelo Operador - Selecione o Caixa"
         Height          =   360
         Left            =   225
         TabIndex        =   5
         Top             =   1275
         Width           =   4725
      End
   End
End
Attribute VB_Name = "TrocarOperadorCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private nCodigoUsuarioAlvo As Integer
Private dDaoTrab As New DAO_DinnamuS.conexao

Function InicializarUI() As Boolean
On Error GoTo sdkjsk


lblNomeOperador = "( " & CodUsuario & " ) - " & vNomeUsuario
If Not dDaoTrab.AbrirConexaoUniversal(True) Then
    MsgBox "Não foi possível abrir a conexão", vbInformation
    Exit Function
End If

If Not Inicializar_CbCaixas(CInt(CodUsuario)) Then
   MsgBox "Não foi possível listar os caixa do operador", vbInformation
    Exit Function
End If






InicializarUI = True

Exit Function
sdkjsk:
MsgBox Err.Description

End Function

Function Inicializar_CbCaixas(nCodigoOperador As Integer) As Boolean
On Error GoTo kdskdjsk

Set dcCaixasAbertos.RowSource = dDaoTrab.GerarResultSet("select codigo,cast(codigo as varchar) + '-' + nome  nome from caixas where operadorcx=" & nCodigoOperador & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " and status='A'")
dcCaixasAbertos.ListField = "Nome"
dcCaixasAbertos.BoundColumn = "Codigo"

Inicializar_CbCaixas = True


Exit Function
kdskdjsk:
MsgBox Err.Description
End Function

Private Sub Command1_Click()

End Sub

Private Sub cmdTrocar_Click()
On Error GoTo skdjsk


If Not ValidarDados Then Exit Sub

If MsgBox("Confirma a troca do operador de Caixa?", vbInformation + vbYesNo) = vbYes Then
    If RealizarTrocaOperadorCaixa(CInt(CodUsuario), nCodigoUsuarioAlvo, CInt(dcCaixasAbertos.BoundText)) Then
        MsgBox "Troca de operador Realizada com sucesso", vbInformation
        nCodigoUsuarioAlvo = 0
        LimparCampos
        InicializarUI
    Else
        MsgBox "Não foi possível realizar a troca do operador de Caixa", vbInformation
    End If
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Function LimparCampos()
        dcCaixasAbertos.BoundText = "-1"
        txtLogin = ""
        txtSenha = ""
        lblNomeOperadorCaixa = ""
End Function
Function ValidarDados() As Boolean
On Error GoTo kdjskjd

If Not IsNumeric(dcCaixasAbertos.BoundText) Then
    MsgBox "É necessário escolher um caixa", vbInformation
    Exit Function
End If

If nCodigoUsuarioAlvo = 0 Then
    MsgBox "Não foi informado um operador alvo", vbInformation
    Exit Function
End If

ValidarDados = True

Exit Function
kdjskjd:
MsgBox Err.Description
End Function

Private Sub Form_Activate()
On Error GoTo djsdjk

If VerificaAcesso("TrocarOperadorCx", , False) = 0 Then
   MsgBox "Acesso negado !!", vbInformation
   Unload Me
End If

If Not InicializarUI() Then Exit Sub

Exit Sub

djsdjk:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub txtLogin_LostFocus()
On Error GoTo skjskd
Dim rstTmp As New ADODB.Recordset
If Len(Trim(txtLogin)) > 0 Then
   Set rstTmp = dDaoTrab.GerarResultSet("select * from usuario where sigla='" & Replace(txtLogin, "'", "") & "' and isnull(bloqueio,0)=0 ")
   
   With rstTmp
        If .RecordCount > 0 Then
        
            If !Codigo = CInt(CodUsuario) Then
                MsgBox "Você não pode utilizar o mesmo operador que esta logado", vbInformation
                txtLogin = ""
                txtLogin.SetFocus
            Else
                If VerificarSeOpedadorPossuiMaisDeUmCaixaAberto(!Codigo) Then
                   lblNomeOperadorCaixa = !nome
                Else
                    txtLogin = ""
                    lblNomeOperadorCaixa = ""
                    txtLogin.SetFocus
                End If
            End If
        Else
            MsgBox "Usuário não localizado", vbInformation
            lblNomeOperadorCaixa = ""
            txtLogin = ""
            txtLogin.SetFocus
        End If
   End With
End If




Exit Sub
skjskd:
MsgBox Err.Description
End Sub
Function VerificarSituacaoOperador(rstDadosUsuario As ADODB.Recordset) As Boolean
On Error GoTo sdkjsk

VerificarSituacaoOperador = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function
Function RealizarTrocaOperadorCaixa(nCodigoOperadorAtual As Integer, nCodigoNovoOperador As Integer, nCodigoCaixa As Integer) As Boolean
On Error GoTo skdjskda

RealizarTrocaOperadorCaixa = dDaoTrab.ExecutaSQL("update caixas set operadorcx =" & nCodigoNovoOperador & " where operadorcx=" & nCodigoOperadorAtual & " and codigo=" & nCodigoCaixa)


Exit Function
skdjskda:
MsgBox Err.Description
End Function

Private Sub txtSenha_LostFocus()
On Error GoTo skjskd

If Len(Trim(txtSenha)) > 0 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dDaoTrab.GerarResultSet("select * from usuario where sigla='" & Replace(txtLogin, "'", "") & "' and senha='" & Replace(txtSenha, "'", "") & "' and  isnull(bloqueio,0)=0")
   If rstTmp.RecordCount > 0 Then
        If VerificarSituacaoOperador(rstTmp) Then
           nCodigoUsuarioAlvo = rstTmp!Codigo
        End If
   Else
        MsgBox "Senha inválida !", vbInformation
        txtSenha = ""
        txtSenha.SetFocus
   End If
End If




Exit Sub
skjskd:
MsgBox Err.Description

End Sub

Function VerificarSeOpedadorPossuiMaisDeUmCaixaAberto(nCodigoUsuarioAlvoCaixa As Integer) As Boolean
On Error GoTo sdjskj



If dDaoTrab.GerarResultSet("select 1 from caixas where status='A' and operadorcx=" & nCodigoUsuarioAlvoCaixa).RecordCount >= 1 Then
   If dDaoTrab.GerarResultSet("select 1 from usuario where codigo=" & nCodigoUsuarioAlvoCaixa & " and isnull(gerente,0)=1").RecordCount = 0 Then
      MsgBox "O Operador " & UCase("ja possui um caixa aberto em seu Nome") & ". Somente Gerentes podem possuir mais de um caixa aberto simultaneamente", vbInformation
      Exit Function
   End If
End If

If dDaoTrab.GerarResultSet("select 1 from usuario where codigo=" & nCodigoUsuarioAlvoCaixa & " and isnull(gerente,0)=0 and isnull(caixa,0)=0 and isnull(Acesso_Sistema,0)=0 and isnull(Acesso_caixa,0)=0").RecordCount = 1 Then
   MsgBox "O Operador não pode ser um vendedor", vbInformation
   Exit Function
End If

VerificarSeOpedadorPossuiMaisDeUmCaixaAberto = True

Exit Function
sdjskj:
MsgBox Err.Description

End Function


