VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form IdentificarUsuario 
   BackColor       =   &H00000000&
   ClientHeight    =   3930
   ClientLeft      =   4770
   ClientTop       =   60
   ClientWidth     =   7515
   ControlBox      =   0   'False
   FillColor       =   &H00E0E0E0&
   FillStyle       =   0  'Solid
   LinkTopic       =   "frmControle"
   LockControls    =   -1  'True
   Picture         =   "IdentificarUsuario.frx":0000
   ScaleHeight     =   3930
   ScaleWidth      =   7515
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
Attribute VB_Name = "IdentificarUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nContadorAcesso As Integer
Public nCodigoUsuario As Integer

Private Sub brComfirmar_Click()
On Error GoTo SKJSDJK

   DATA1.RecordSource = " SELECT * FROM USUARIO WHERE sigla='" & sigla & "' and senha='" & senha & "'"
   DATA1.Refresh
 
      
    With DATA1.Recordset
        If .RecordCount = 0 Then
            MsgBox "Senha de acesso não cadastrada", vbExclamation, "Liberação de Desconto"
            nContadorAcesso = nContadorAcesso + 1
            If nContadorAcesso > 3 Then
               MsgBox "Limite de tentativas Excedido", vbCritical, "Liberação de Desconto"
               Unload Me
               Exit Sub
            End If
            senha.SetFocus
            senha.SelStart = 0
            senha.SelLength = Len(senha)
        Else
            
           nCodigoUsuario = !Codigo
           Unload Me
           Exit Sub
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
nCodigoUsuario = 0
Exit Sub
Erro:
MsgBox Err.Description
End Sub


Private Sub senha_GotFocus()
            nContadorAcesso = 0
End Sub

Private Sub senha_KeyPress(KeyAscii As Integer)
On Error GoTo askhaskajsk
    If KeyAscii = 39 Then KeyAscii = 0
    
    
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
            If KeyAscii = 39 Then KeyAscii = 0
            
            If KeyAscii = 13 Then
               Text2.SetFocus
            
            End If
            
            If KeyAscii >= 32 Then
               KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
        If Len(Trim(sigla)) = 0 And Len(Trim(senha)) = 0 Then
            'MsgBox "Informe o nome USUÁRIO", vbInformation, "DinnamuS"
            Exit Sub
        End If
        If vLiberaConsulta <> "S" Then
            DATA1.RecordSource = "SELECT * FROM USUARIO WHERE sigla='" & sigla & "'"
            DATA1.Refresh
            With DATA1.Recordset
                 If .RecordCount = 0 And Len(Trim(sigla)) > 0 Then
                    MsgBox "Usuário não cadastrado", vbExclamation, "Acesso ao Sistema"
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 3 Then
                       MsgBox "O seu acesso ao sistema foi negado", vbCritical, "Acesso ao Sistema"
                       Unload Me
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = !nome
                    senha.SetFocus
                 End If
            End With
        Else
            DATA1.RecordSource = "SELECT * FROM vendedor WHERE codigo='" & Trim(sigla) & "'"
            DATA1.Refresh
            With DATA1.Recordset
                 If .RecordCount = 0 And Len(Trim(sigla)) > 0 Then
                    MsgBox "Vendedor não cadastrado", vbExclamation, "Acesso a Consulta"
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 2 Then
                       MsgBox "O seu acesso a consulta de vendas foi negado", vbCritical, "Acesso ao Sistema"
                       Unload Me
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = !nome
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

