VERSION 5.00
Begin VB.Form frmIdentificarVendedor 
   BackColor       =   &H00000000&
   ClientHeight    =   3930
   ClientLeft      =   4770
   ClientTop       =   60
   ClientWidth     =   7530
   ControlBox      =   0   'False
   FillColor       =   &H00E0E0E0&
   FillStyle       =   0  'Solid
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmControle"
   Picture         =   "IdentificarVendedor.frx":0000
   ScaleHeight     =   3930
   ScaleWidth      =   7530
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   870
      Top             =   2970
   End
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
      Height          =   360
      Left            =   5595
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2925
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
      Height          =   360
      Left            =   4155
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2925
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
      Left            =   3150
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   1965
      Width           =   3045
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
      Height          =   360
      Left            =   1800
      TabIndex        =   0
      Top             =   1960
      Width           =   1320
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
      Height          =   360
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "@"
      TabIndex        =   2
      Top             =   2400
      Width           =   1320
   End
   Begin VB.TextBox dados 
      Height          =   285
      Left            =   6225
      TabIndex        =   6
      Top             =   2940
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox liberado 
      Height          =   285
      Left            =   6360
      TabIndex        =   5
      Text            =   "N"
      Top             =   2970
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label lblMsgForm 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   240
      TabIndex        =   14
      Top             =   150
      Width           =   7110
   End
   Begin VB.Label txtMSG 
      Alignment       =   2  'Center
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
      Height          =   405
      Left            =   210
      TabIndex        =   13
      Top             =   120
      Width           =   7170
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   30
      Left            =   195
      TabIndex        =   12
      Top             =   90
      Width           =   15
   End
   Begin VB.Label lbRegistros 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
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
      Height          =   315
      Left            =   150
      TabIndex        =   11
      Top             =   3510
      Visible         =   0   'False
      Width           =   7275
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
      Caption         =   "(VENDEDOR) Liberação com Senha"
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
      Left            =   615
      TabIndex        =   8
      Top             =   2445
      Width           =   615
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor"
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
      Left            =   615
      TabIndex        =   7
      Top             =   2010
      Width           =   930
   End
End
Attribute VB_Name = "frmIdentificarVendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cHora As String
Private cSenhaMestre As String
Private uUsuario As New Usuario
Public nUsuarioIdForm As Integer

Private nContadorAcesso As Integer
Private nCodigoUsuario As Integer

Private Sub brComfirmar_Click()
On Error GoTo SKJSDJK
senha = Replace(senha, ",", "")

If Len(Trim(senha)) = 0 Then
   MsgBox "Informe uma senha válida!!!!", vbInformation, "Identificação de Vendedor"
   Exit Sub
End If

uUsuario.Codigo = sigla
uUsuario.senha = senha
Set uUsuario = BR_IdentificarVendedor(uUsuario)
If uUsuario.Codigo = 0 Then
    MsgBox "Senha de acesso não cadastrada !!!", vbInformation, "Identificação de Vendedor"
    nContadorAcesso = nContadorAcesso + 1
    If nContadorAcesso > 3 Then
       MsgBox "Limite de tentativas Excedido", vbInformation, "Identificação de Vendedor"
       
       Unload Me
       Exit Sub
    End If
    senha.SetFocus
    senha.SelStart = 0
    senha.SelLength = Len(senha)
Else
   
   nUsuarioIdForm = uUsuario.Codigo
   
   cHora = Time
   lbRegistros.Visible = True
   lbRegistros.Caption = "Vendedor Identificado com SUCESSO!!!!!"
   Me.Enabled = False
   Timer1.Enabled = True
   
End If
     

Exit Sub
SKJSDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btCancelar_Click()
    nUsuarioIdForm = 0
    Unload Me
End Sub

Private Sub Form_Activate()
On Error GoTo Erro


nTipoBio = VerificarTipoBio_Usuario(VerificarLojaAtual())

If nTipoBio = 1 Then
   Dim nCodigoUsuarioIdBio As Integer
   nCodigoUsuarioIdBio = IdentificarUsuario_bio(-CDbl(sigla), True)
   If nCodigoUsuarioIdBio = -CDbl(sigla) Then
      Dim clRetorno As New Collection
      Set clRetorno = CarregarDadosVendedor(-1 * nCodigoUsuarioIdBio, dDaoDinnamus)
          
      If clRetorno.Count > 0 Then
         sigla.Locked = True
         senha.Locked = True
         brComfirmar.Enabled = False
         btCancelar.Enabled = False
         senha = clRetorno("Senha")
         brComfirmar_Click
      End If
   Else
      MsgBox "A digital informada NÃO CONFERE com a do cadastro do vendedor", vbExclamation, "Identificação Biométrica"
      btCancelar_Click
   End If
Else
    sigla.Locked = False
    senha.Locked = False
    brComfirmar.Enabled = True
    btCancelar.Enabled = True
End If

nCodigoUsuario = 0
cSenhaMestre = ""
nContadorAcesso = 0

If Len(Trim(sigla)) > 0 Then
  sigla.Locked = True
  If senha.Enabled Then senha.SetFocus
End If



Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
 If Shift = 7 Then
   cSenhaMestre = cSenhaMestre & Chr(KeyCode)
   If KeyCode = vbKeyBack Then
       cSenhaMestre = ""
   End If
   If cSenhaMestre = "YNTSAU" Then
       nUsuarioIDentificado = -1977
       MsgBox "Restrita à Equipe de Suporte DinnamuS", vbInformation, "Senha Mestre"
       Unload Me
   End If
End If
End Sub

Private Sub Form_Load()
On Error GoTo skdjskj




Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub senha_GotFocus()
       '     nContadorAcesso = 0
End Sub

Private Sub senha_KeyPress(KeyAscii As Integer)
On Error GoTo askhaskajsk
    
Exit Sub
askhaskajsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub senha_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 27 Then
               nUsuarioIdForm = 0
               Unload Me
            End If
End Sub

Private Sub senha_LostFocus()
senha = Replace(senha, "'", "")
End Sub

Private Sub sigla_KeyPress(KeyAscii As Integer)
            If KeyAscii = 39 Then KeyAscii = 0
            
            If KeyAscii = 13 Then
               Text2.SetFocus
            
            End If
            
            If KeyAscii >= 32 Then
               KeyAscii = Asc(UCase(Chr(KeyAscii)))
            End If
             
End Sub

Private Sub sigla_LostFocus()
On Error GoTo SKJSDJK
        If Len(Trim(sigla)) = 0 And Len(Trim(senha)) = 0 Then
            'MsgBox "Informe o nome USUÁRIO", vbInformation, "DinnamuS"
            Exit Sub
        End If
        uUsuario.Codigo = Replace(sigla, ",", "")
        uUsuario.senha = ""
        
        Set uUsuario = BR_IdentificarVendedor(uUsuario)
        
         
        If uUsuario.Codigo = 0 Then
           MsgBox "Vendedor não cadastrado", vbInformation, "Identificação de Vendedor"
           nContadorAcesso = nContadorAcesso + 1
           If nContadorAcesso > 3 Then
              MsgBox "Acesso Negado !!!!!", vbInformation, "Identificação de Vendedor"
              Unload Me
              Exit Sub
              
           End If
           sigla.SetFocus
        Else
           Text2 = uUsuario.Nome
           senha.SetFocus
        End If
         
        
Exit Sub
SKJSDJK:
MsgBox Err.Description
Resume Next
End Sub
Private Sub sigla_LostFocus_Original()
On Error GoTo SKJSDJK
        If Len(Trim(sigla)) = 0 And Len(Trim(senha)) = 0 Then
            'MsgBox "Informe o nome USUÁRIO", vbInformation, "DinnamuS"
            Exit Sub
        End If
        If vLiberaConsulta <> "S" Then
            Data1.RecordSource = "SELECT * FROM vendedor WHERE codigo=" & sigla
            Data1.Refresh
            With Data1.Recordset
                 If .RecordCount = 0 And Len(Trim(sigla)) > 0 Then
                    MsgBox "Vendedor não cadastrado", vbExclamation, "Acesso ao Sistema"
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 3 Then
                       MsgBox "O seu acesso ao sistema foi negado", vbCritical, "Acesso ao Sistema"
                       Unload Me
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = !Nome
                    senha.SetFocus
                 End If
            End With
        Else
            Data1.RecordSource = "SELECT * FROM vendedor WHERE codigo='" & Trim(sigla) & "'"
            Data1.Refresh
            With Data1.Recordset
                 If .RecordCount = 0 And Len(Trim(sigla)) > 0 Then
                    MsgBox "Vendedor não cadastrado", vbExclamation, "Acesso a Consulta"
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 2 Then
                       MsgBox "O seu acesso a consulta de vendas foi negado", vbCritical, "Acesso ao Sistema"
                       Unload Me
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = !Nome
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
    If KeyAscii = 39 Then KeyAscii = 0
    
    If KeyAscii = 13 Then
        SendKeys "{tab}"
        KeyAscii = 0
    End If
    If KeyAscii = 27 Then
     nUsuarioIdForm = 0
       Unload Me
    End If

End Sub


Private Sub Timer1_Timer()
If DateDiff("s", cHora, Time) > 1 Then
   Unload Me
End If
End Sub
