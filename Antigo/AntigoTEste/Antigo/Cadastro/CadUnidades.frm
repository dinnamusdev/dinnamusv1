VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form CadUnidades 
   BackColor       =   &H00DDEEF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Unidades"
   ClientHeight    =   6480
   ClientLeft      =   4680
   ClientTop       =   2100
   ClientWidth     =   6645
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "CadUnidades.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6480
   ScaleWidth      =   6645
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btAlterar 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Alterar &Cadastro - F5"
      Height          =   270
      Left            =   4590
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3480
      Width           =   1935
   End
   Begin VB.ComboBox cbDestino 
      Height          =   330
      ItemData        =   "CadUnidades.frx":1E5A
      Left            =   1080
      List            =   "CadUnidades.frx":1E64
      Locked          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   4860
      Width           =   1935
   End
   Begin VB.TextBox txSimbolo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5400
      Locked          =   -1  'True
      MaxLength       =   4
      TabIndex        =   6
      Top             =   4440
      Width           =   975
   End
   Begin VB.TextBox txNome 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1080
      Locked          =   -1  'True
      MaxLength       =   20
      TabIndex        =   5
      Top             =   4440
      Width           =   4215
   End
   Begin VB.TextBox txCodigo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   240
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   4440
      Width           =   735
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      Height          =   765
      Left            =   240
      Picture         =   "CadUnidades.frx":1E77
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5505
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   1935
      Picture         =   "CadUnidades.frx":2A36
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5505
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   3630
      Picture         =   "CadUnidades.frx":34AA
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   5505
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   5325
      Picture         =   "CadUnidades.frx":4120
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5505
      Width           =   1095
   End
   Begin VB.TextBox procurar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2400
      TabIndex        =   2
      Top             =   165
      Width           =   3975
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadUnidades.frx":4D22
      Height          =   2880
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   6405
      _ExtentX        =   11298
      _ExtentY        =   5080
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14680062
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "UNIDADES CADASTRADAS"
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "Nome"
         Caption         =   "Descrição"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "Simbolo"
         Caption         =   "Símbolo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "Destino"
         Caption         =   "Venda/Compra"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            Alignment       =   2
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   2580,095
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc adoUnidade 
      Height          =   330
      Left            =   0
      Top             =   2400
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
      EOFAction       =   2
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
      RecordSource    =   "select * from TabUnidades where idunico=null"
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
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   330
      Left            =   0
      Top             =   2640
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
      EOFAction       =   2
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
      RecordSource    =   "SELECT * FROM ProdutoUnidade WHERE idunico is null"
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
   Begin VB.Label lbAviso 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Unidade Padrão do Sistema"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   210
      Left            =   3120
      TabIndex        =   20
      Top             =   4920
      Visible         =   0   'False
      Width           =   2250
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H00D1E0E2&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Cadastro da Unidade"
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
      Left            =   120
      TabIndex        =   19
      Top             =   3840
      Width           =   6405
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Unidade de"
      Height          =   210
      Left            =   240
      TabIndex        =   18
      Top             =   4920
      Width           =   810
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Símbolo:"
      Height          =   210
      Left            =   5400
      TabIndex        =   17
      Top             =   4200
      Width           =   600
   End
   Begin VB.Label lbNome 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nome:"
      Height          =   210
      Left            =   1080
      TabIndex        =   16
      Top             =   4200
      Width           =   450
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      Height          =   210
      Left            =   240
      TabIndex        =   15
      Top             =   4200
      Width           =   540
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      TabIndex        =   14
      Top             =   5400
      Width           =   6405
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Procurar Unidade (Descrição):"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   2
      Left            =   240
      TabIndex        =   0
      Top             =   210
      Width           =   2145
   End
   Begin VB.Label Label2 
      BackColor       =   &H00D8E1E7&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   120
      Width           =   6405
   End
   Begin VB.Label Label3 
      BackColor       =   &H00DDEEF2&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   120
      TabIndex        =   13
      Top             =   3840
      Width           =   6405
   End
End
Attribute VB_Name = "CadUnidades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Activate()
On Error GoTo asdjsakd
    
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    cmdAdd.SetFocus
    
    adoUnidade.RecordSource = "SELECT * FROM TabUnidades WHERE Loja=" & Form1.vCodigoLoja & " ORDER BY Codigo"
    adoUnidade.Refresh
    adoConsulta.Refresh


Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr

    With adoUnidade.Recordset
        .AddNew
        !Loja = Form1.lojaAtual.Recordset!Codigo
        .Update
        adoConsulta.RecordSource = "SELECT * FROM TabUnidades WHERE idunico=" & !idunico
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount > 0 Then
            txCodigo.Text = adoConsulta.Recordset!Codigo
        End If
    End With
    DataGrid1.Enabled = False
    txNome.Locked = False
    txSimbolo.Locked = False
    cbDestino.Locked = False
    PROCURAR.Enabled = True
    btAlterar.Caption = "Cancelar &Cadastro - F5"
    txNome.SetFocus
    
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

    If Len(Trim(txNome.Text)) <= 0 Then
        MsgBox "O Campo NOME não pode estar em branco.", vbInformation, "Automação DinnamuS"
        txNome.SetFocus
    ElseIf Len(Trim(txSimbolo.Text)) <= 0 Then
        MsgBox "O Campo SÍMBOLO não pode estar em branco.", vbInformation, "Automação DinnamuS"
        txSimbolo.SetFocus
    ElseIf Len(Trim(cbDestino.Text)) <= 0 Then
        MsgBox "O Campo DESTINO não pode estar em branco.", vbInformation, "Automação DinnamuS"
        cbDestino.SetFocus
    End If
    
    With adoUnidade.Recordset
        If .AbsolutePosition > 0 Then
            !criacao = "U"
            !nome = Trim(txNome.Text)
            !Simbolo = Trim(txSimbolo.Text)
            If cbDestino = "Compra" Then
                !Destino = "C"
            ElseIf cbDestino = "Venda" Then
                !Destino = "V"
            End If
            .Update
        End If
        adoUnidade.Refresh
    End With

    DataGrid1.Enabled = True
    txNome.Locked = True
    txSimbolo.Locked = True
    cbDestino.Locked = True
    btAlterar.Caption = "Alterar &Cadastro - F5"
    adoUnidade.Recordset.MoveLast
    DataGrid1.SetFocus

Exit Sub
UpdateErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
If Left(Err.Description, 1) = "1" Then
    adoUnidade.Refresh
End If
Resume Next
End Sub

Private Sub btAlterar_Click()
On Error GoTo asdjsakd
    
    With adoUnidade.Recordset
        If .AbsolutePosition > 0 Then
            If !criacao <> "S" Or IsNull(!criacao) Then
                If btAlterar.Caption = "Alterar &Cadastro - F5" Then
                    DataGrid1.Enabled = False
                    txNome.Locked = False
                    txSimbolo.Locked = False
                    cbDestino.Locked = False
                    txNome.SetFocus
                ElseIf btAlterar.Caption = "Cancelar &Cadastro - F5" Then
                    DataGrid1.Enabled = True
                    txNome.Locked = True
                    txSimbolo.Locked = True
                    cbDestino.Locked = True
                    btAlterar.Caption = "Alterar &Cadastro - F5"
                    If IsNull(!criacao) Then
                        cmdDelete_Click
                    End If
                End If
            End If
        End If
    End With

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
    
    With adoUnidade.Recordset
        If .AbsolutePosition > 0 Then
            If !criacao <> "S" Or IsNull(!criacao) Then
                .Delete
                .MoveFirst
                DataGrid1.SetFocus
            End If
        End If
    End With

Exit Sub
DeleteErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
If Left(Err.Description, 1) = "1" Then
    adoUnidade.Refresh
    DataGrid1.SetFocus
    Exit Sub
End If
Resume Next
End Sub

Private Sub cmdClose_Click()
On Error GoTo dkjsdk
    With adoUnidade.Recordset
        If .AbsolutePosition > 0 Then
            If btAlterar.Caption = "Cancelar &Cadastro" Then
                DataGrid1.Enabled = True
                txNome.Locked = True
                txSimbolo.Locked = True
                cbDestino.Locked = True
                btAlterar.Caption = "Alterar &Cadastro"
                If IsNull(!criacao) Then
                    cmdDelete_Click
                End If
            End If
        End If
    End With
    Unload Me
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dkjsdk
    
    With adoUnidade.Recordset
        If .AbsolutePosition > 0 Then
            txCodigo = IIf(IsNull(!Codigo) Or Len(Trim(!Codigo)) <= 0, "", !Codigo)
            txNome = IIf(IsNull(!nome) Or Len(Trim(!nome)) <= 0, "", !nome)
            txSimbolo = IIf(IsNull(!Simbolo) Or Len(Trim(!Simbolo)) <= 0, "", !Simbolo)
            If IsNull(!Destino) = False Then
                If !Destino = "C" Then
                    cbDestino = "Compra"
                ElseIf !Destino = "V" Then
                    cbDestino = "Venda"
                Else
                    cbDestino = ""
                End If
            Else
                cbDestino = "Venda"
            End If
            If !criacao = "S" Then
                lbAviso.Visible = True
                BloqueiaCampos False
            Else
                BloqueiaCampos True
                lbAviso.Visible = False
            End If
        End If
    End With

Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub procurar_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjsdk

If KeyCode >= 32 Then
    adoUnidade.RecordSource = "SELECT * FROM TabUnidades WHERE nome LIKE '" & PROCURAR.Text & "%' and loja = " & Form1.lojaAtual.Recordset!Codigo & " order by nome "
    adoUnidade.Refresh
End If

Atalhos KeyCode, Shift

Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BloqueiaCampos(Parametro As Boolean)
On Error GoTo dkjsdk

    txCodigo.Enabled = Parametro
    txNome.Enabled = Parametro
    txSimbolo.Enabled = Parametro
    cbDestino.Enabled = Parametro
    PROCURAR.Enabled = Parametro
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjsdk

    If KeyCode = vbKeyF2 Then
        cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
        cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
        cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
        cmdClose_Click
    ElseIf KeyCode = vbKeyF5 Then
        btAlterar_Click
    End If
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txNome_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        txSimbolo.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txNome_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txSimbolo_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        cbDestino.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbDestino_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        cmdUpdate.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub txSimbolo_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cbDestino_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub btAlterar_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub


