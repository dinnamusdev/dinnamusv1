VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form frmEscolhaCaixa 
   BackColor       =   &H00000000&
   BorderStyle     =   5  'Sizable ToolWindow
   ClientHeight    =   1980
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   5790
   ControlBox      =   0   'False
   Icon            =   "frmEscolhaCaixa.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1980
   ScaleWidth      =   5790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Height          =   1990
      Left            =   10
      TabIndex        =   0
      Top             =   -60
      Width           =   5760
      Begin VB.CommandButton btCancelar 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Cancelar"
         Height          =   375
         Left            =   3900
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1440
         Width           =   1695
      End
      Begin VB.CommandButton btAcessar 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Acessar"
         Height          =   375
         Left            =   180
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1440
         Width           =   1695
      End
      Begin VB.ComboBox cmbCaixas 
         BackColor       =   &H00FFFFFF&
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
         ItemData        =   "frmEscolhaCaixa.frx":1CFA
         Left            =   180
         List            =   "frmEscolhaCaixa.frx":1CFC
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   960
         Width           =   5415
      End
      Begin VB.Label lbT2 
         BackColor       =   &H00000000&
         Caption         =   "Escolha qual caixa em funcionamento você deseja ter acesso:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   3
         Top             =   600
         Width           =   5415
      End
      Begin VB.Label lbT1 
         BackColor       =   &H00000000&
         Caption         =   "CAIXAS DISPONÍVEIS AO GERENTE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   720
         TabIndex        =   1
         Top             =   165
         Width           =   4215
      End
   End
   Begin MSAdodcLib.Adodc CaixaAberto 
      Height          =   330
      Left            =   0
      Top             =   1680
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
      RecordSource    =   ""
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
   Begin MSAdodcLib.Adodc Consulta 
      Height          =   330
      Left            =   1200
      Top             =   1680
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
      RecordSource    =   ""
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
End
Attribute VB_Name = "frmEscolhaCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vCodLojaAtual As Integer
Public vCodcaixa As Integer
Public vCodVenda As Integer
Public vCodOperador As Integer
Public vNomecaixa As String
Public vNomeOperador As String
Public vTroca As String

Private Sub cmbCaixas_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjskdj
            If KeyAscii = 27 Then
               KeyAscii = 0
               KeyCode = 0
               frmControle.vInicio = True
               btCancelar_Click
            ElseIf KeyAscii = 13 Then
               btAcessar_Click
            End If
            KeyAscii = 0
Exit Sub
sdkjskdj:
If vTroca <> "S" Then
    frmControle.vGerenteCaixa = 1
Else
    LiberarComSenha.vGerenteCaixa = 1
End If
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
    Dim Str As String
    vCodcaixa = 0
    vNomecaixa = ""
    vNomeOperador = ""
    If vTroca <> "S" Then
        vCodLojaAtual = CInt(Trim(frmControle.txCodLoja.Text))
    Else
        vCodLojaAtual = Form1.vCodigoLoja
    End If
    Str = "SELECT caixas.*, usuario.nome AS NomeOperador, usuario.codvenda AS CodVenda FROM caixas INNER JOIN usuario ON caixas.OperadorCX = usuario.codigo WHERE caixas.Status = 'A' AND caixas.loja =" & CStr(Trim(vCodLojaAtual))
    CaixaAberto.RecordSource = Str
    CaixaAberto.Refresh

    With CaixaAberto.Recordset

        If .RecordCount = 0 Then
            If vTroca = "S" Then
                If MsgBox("Não foi encontrado menhum caixa em operação. Você ainda deseja ter acesso ao sistema?", vbYesNo + vbInformation, "DinnamuS - Aviso") = vbYes Then
                    LiberarComSenha.vGerenteCaixa = 2
                Else
                    LiberarComSenha.vGerenteCaixa = 1
                End If
                Unload Me
                Exit Sub
            Else
                If MsgBox("Não foi encontrado menhum caixa em operação. Você ainda deseja ter acesso ao sistema?", vbYesNo + vbInformation, "DinnamuS - Aviso") = vbYes Then
                    frmControlevGerenteCaixa = 0
                    frmControle.vGerenteCaixa = 2
                Else
                    frmControle.vGerenteCaixa = 1
                End If
                Unload Me
                Exit Sub
            End If
        Else
            .MoveFirst
            While Not .EOF
                If vCodcaixa <> !Codigo Then
                    vCodcaixa = !Codigo
                    vNomecaixa = !nome
                    vCodOperador = !OperadorCX
                    vNomeOperador = !NomeOperador
                    vCodVenda = IIf(IsNull(!codvenda), 0, !codvenda)
                    cmbCaixas.AddItem (CStr(vCodcaixa) & " | " & vNomecaixa & " | Operador | " & vCodOperador & " | " & vNomeOperador) & " | " & vCodVenda
                End If
                .MoveNext
            Wend
        End If
    End With
    cmbCaixas.SetFocus
Exit Sub
Erro:
If vTroca <> "S" Then
    frmControle.vGerenteCaixa = 1
Else
    LiberarComSenha.vGerenteCaixa = 1
End If
MsgBox Err.Description
Resume Next
End Sub

Private Sub btAcessar_Click()
On Error GoTo Erro
If Trim(cmbCaixas.Text) <> "CAIXAS DISPONÍVEIS." And Len(Trim(cmbCaixas.Text)) > 0 Then
    Dim varCMD As Variant
    varCMD = Split(cmbCaixas, " | ", 7, vbTextCompare)
    vCodcaixa = varCMD(0)
    vNomecaixa = varCMD(1)
    vCodOperador = varCMD(3)
    vNomeOperador = varCMD(4)
    vCodVenda = varCMD(5)
    If vTroca = "S" Then
        LiberarComSenha.vGerenteCaixa = 2
        LiberarComSenha.vNomeUsuarioCaixa = vNomeOperador
        LiberarComSenha.vCodCaixaGerente = vCodcaixa
        LiberarComSenha.vCodVendGerent = vCodVenda
        LiberarComSenha.vOperadorCaixaGerente = vCodOperador
    Else
        frmControle.vGerenteCaixa = 2
        frmControle.vNomeUsuarioCaixa = vNomeOperador
        frmControle.vCodCaixaGerente = vCodcaixa
        frmControle.vCodVendGerent = vCodVenda
        frmControle.vOperadorCaixaGerente = vCodOperador
    End If
    Unload Me
Else
    btCancelar_Click
End If
Exit Sub
Erro:
If vTroca <> "S" Then
    frmControle.vGerenteCaixa = 1
Else
    LiberarComSenha.vGerenteCaixa = 1
End If
MsgBox Err.Description
Resume Next
End Sub

Private Sub btCancelar_Click()
On Error GoTo Erro
    If vTroca = "S" Then
        LiberarComSenha.vGerenteCaixa = 1
    Else
        frmControle.vGerenteCaixa = 1
    End If
    Unload Me
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

 
