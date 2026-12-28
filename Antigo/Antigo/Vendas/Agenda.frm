VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form frmAgenda 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   7530
   ClientLeft      =   2100
   ClientTop       =   945
   ClientWidth     =   9525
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
   Icon            =   "Agenda.frx":0000
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   Palette         =   "Agenda.frx":1CFA
   ScaleHeight     =   7530
   ScaleWidth      =   9525
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame fraVendedor 
      BackColor       =   &H00FFFFFF&
      Height          =   3315
      Left            =   1560
      TabIndex        =   8
      Top             =   1320
      Visible         =   0   'False
      Width           =   7215
      Begin VB.CommandButton btSelecionar 
         Caption         =   "&Selecionar"
         Height          =   375
         Left            =   5640
         TabIndex        =   10
         Top             =   2865
         Width           =   1455
      End
      Begin VB.ListBox lstVendedores 
         BackColor       =   &H00E3FEFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3000
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   5415
      End
   End
   Begin VB.Frame fraClientes 
      Height          =   4935
      Left            =   4775
      TabIndex        =   11
      Top             =   1260
      Visible         =   0   'False
      Width           =   4720
      Begin VB.TextBox txNomeCliente 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   30
         TabIndex        =   13
         Top             =   120
         Width           =   4660
      End
      Begin MSDataGridLib.DataGrid dgrClientes 
         Bindings        =   "Agenda.frx":6790
         Height          =   4380
         Left            =   30
         TabIndex        =   12
         Top             =   510
         Width           =   4650
         _ExtentX        =   8202
         _ExtentY        =   7726
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14941951
         HeadLines       =   1
         RowHeight       =   17
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   1
         BeginProperty Column00 
            DataField       =   "nome"
            Caption         =   "Cadastro de Clientes"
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
            BeginProperty Column00 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   4034,835
            EndProperty
         EndProperty
      End
   End
   Begin VB.CommandButton btSair 
      BackColor       =   &H0045C0EF&
      Caption         =   "x"
      Height          =   255
      Left            =   9270
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   -20
      Width           =   255
   End
   Begin VB.Frame fraBarraBranca 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   6735
      Left            =   1320
      TabIndex        =   4
      Top             =   960
      Width           =   320
   End
   Begin MSDataGridLib.DataGrid dgrAgenda 
      Bindings        =   "Agenda.frx":67AA
      CausesValidation=   0   'False
      Height          =   6255
      Left            =   1320
      TabIndex        =   3
      Top             =   1260
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   11033
      _Version        =   393216
      AllowUpdate     =   -1  'True
      Appearance      =   0
      BackColor       =   14941951
      BorderStyle     =   0
      ColumnHeaders   =   -1  'True
      HeadLines       =   1
      RowHeight       =   17
      RowDividerStyle =   6
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "GradeHorarios"
         Caption         =   "Horarios"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "HH:mm:ss"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   4
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "NomeCliente"
         Caption         =   "Clientes"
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
         DataField       =   "Anotacao"
         Caption         =   "Anotações"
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
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2294,929
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   4394,835
         EndProperty
      EndProperty
   End
   Begin DevPowerFlatBttn.FlatBttn fltRemover 
      Height          =   270
      Left            =   7290
      TabIndex        =   2
      Top             =   615
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   476
      AutoSize        =   0   'False
      BorderStyle     =   0
      PlaySounds      =   0   'False
      BackColor       =   16777215
      Caption         =   "&R"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   16777215
      Object.ToolTipText     =   ""
      MousePointer    =   1
      Picture         =   "Agenda.frx":67C2
      PictureOver     =   "Agenda.frx":69D8
   End
   Begin DevPowerFlatBttn.FlatBttn fltAtualizar 
      Height          =   270
      Left            =   2880
      TabIndex        =   1
      Top             =   615
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   476
      AutoSize        =   0   'False
      BorderStyle     =   0
      BackColor       =   0
      Caption         =   "&A"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      HighlightColor  =   16777215
      TextColor       =   16777215
      Object.ToolTipText     =   ""
      MousePointer    =   1
      Picture         =   "Agenda.frx":7649
      PictureOver     =   "Agenda.frx":7861
   End
   Begin DevPowerFlatBttn.FlatBttn fltAdicionar 
      Height          =   270
      Left            =   5085
      TabIndex        =   0
      Top             =   615
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   476
      AutoSize        =   0   'False
      BorderStyle     =   0
      PlaySounds      =   0   'False
      BackColor       =   0
      Caption         =   "&D"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   16777215
      Object.ToolTipText     =   ""
      MousePointer    =   1
      Picture         =   "Agenda.frx":84EC
      PictureOver     =   "Agenda.frx":8716
   End
   Begin MSAdodcLib.Adodc adoConsultas 
      Height          =   330
      Left            =   8040
      Top             =   3840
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=MATRIZ"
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc adoAgenda 
      Height          =   330
      Left            =   7800
      Top             =   3480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"Agenda.frx":93BF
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
   Begin MSAdodcLib.Adodc adoClientes 
      Height          =   330
      Left            =   7800
      Top             =   3120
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * FROM CLIENTES WHERE idunico=0"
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
   Begin VB.Label lbNomeFunc 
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
      Height          =   255
      Left            =   3405
      TabIndex        =   7
      Top             =   975
      Width           =   6075
   End
   Begin VB.Image Image1 
      Height          =   225
      Left            =   1560
      Picture         =   "Agenda.frx":93FF
      Top             =   990
      Width           =   1845
   End
   Begin VB.Image imgAgenda 
      Height          =   7650
      Left            =   15
      Picture         =   "Agenda.frx":9654
      Top             =   0
      Width           =   1335
   End
   Begin VB.Label lbNomeLoja 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   2880
      TabIndex        =   5
      Top             =   0
      Width           =   6600
   End
End
Attribute VB_Name = "frmAgenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vCodvendedor As Integer
Public vCodLoja As Integer
Public vInicioDia As Date
Public vFimDia As Date
Public vIntervalo As Integer
Public vPodeCriarAgenda As Boolean

Public Sub ConsultaClientes(vNome As String)
On Error GoTo Erro
    adoClientes.RecordSource = "SELECT * FROM clientes WHERE nome LIKE'" & vNome & "%' AND Loja=" & vCodLoja & " ORDER BY Nome"
    adoClientes.Refresh
    If adoClientes.Recordset.RecordCount > 0 Then
        adoClientes.Recordset.MoveFirst
    End If
    dgrClientes.Refresh
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Public Sub SelecionaFuncionario()
On Error GoTo Erro
    adoConsultas.RecordSource = "SELECT * FROM vendedor WHERE Codigo=" & vCodvendedor & " AND Loja=" & vCodLoja
    adoConsultas.Refresh
    With adoConsultas.Recordset
        If .RecordCount > 0 Then
           lbNomeFunc.Caption = !nome
        Else
            MsgBox "Funcionário não encontrado.", vbExclamation, "ERRO NA CONSULTA"
            Unload Me
        End If
    End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub CarregaFuncionario()
On Error GoTo Erro
    
If lbNomeLoja.Caption = "Lojas do Sistema DinnamuS." Then
adoConsultas.RecordSource = "SELECT vendedor.codigo, vendedor.nome, vendedor.LOJA, Lojas.Nome AS Nome_Loja FROM vendedor INNER JOIN Lojas ON vendedor.LOJA = Lojas.codigo ORDER BY vendedor.nome"
    adoConsultas.Refresh
    With adoConsultas.Recordset
        lstVendedores.Clear
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                lstVendedores.AddItem !Codigo & " - " & !nome & " | Loja: " & !Nome_Loja & " - " & !loja
                .MoveNext
            Wend
        Else
            MsgBox "Funcionário não encontrado.", vbExclamation, "ERRO NA CONSULTA"
            Unload Me
        End If
    End With
Else
    adoConsultas.RecordSource = "SELECT * FROM Vendedor WHERE Loja=" & vCodLoja
    adoConsultas.Refresh
    With adoConsultas.Recordset
        lstVendedores.Clear
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                lstVendedores.AddItem !Codigo & " - " & !nome
                .MoveNext
            Wend
        Else
            MsgBox "Funcionário não encontrado.", vbExclamation, "ERRO NA CONSULTA"
            Unload Me
        End If
    End With
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub SelecionaLoja()
On Error GoTo Erro

    adoConsultas.RecordSource = "SELECT * FROM lojas WHERE Codigo=" & vCodLoja
    adoConsultas.Refresh
    With adoConsultas.Recordset
        If .RecordCount > 0 Then
           lbNomeLoja.Caption = !nome
        Else
            MsgBox "Loja não encontrado.", vbExclamation, "ERRO NA CONSULTA"
            Unload Me
        End If
    End With
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub MontaAgenda()
On Error GoTo sdskj
Dim vData As String
Dim vTempo As Date
    
voltar:
        vData = InputBox("O sistema inicia o dia da agenda as 08:00:00 horas, caso você queria iniciar em outro horário, digite a hora inicial no campo abaixo, no formato hh:mm:ss.")
        If Len(Trim(vData)) = 0 Then
            vInicioDia = "08:00:00"
        ElseIf IsDate(vData) = False Then
            MsgBox "Horário inválido, digite novamente no formato hh:mm:ss", vbExclamation, "Hora Inválida"
            GoTo voltar
        ElseIf IsDate(vData) = True Then
            vInicioDia = vData
        End If
voltar2:
        vData = ""
        vData = InputBox("O intervalo de tempo do sistema é de 15 minutos. Caso você queria outro intervalo de minutos, digite-o no campo abaixo.")
        If Len(vData) = 0 Then
            vIntervalo = 15
        ElseIf IsNumeric(vData) = False Then
            MsgBox "Intervalo inválido inválido, digite novamente.", vbExclamation, "Hora Inválida"
            GoTo voltar2
        ElseIf IsNumeric(vData) = True Then
            vIntervalo = vData
        End If
voltar3:
        vData = ""
        vData = InputBox("O sistema termina o dia da agenda as 22:00:00 horas, caso você queria terminar em outro horário, digite a hora inicial no campo abaixo, no formato hh:mm:ss.")
        If Len(vData) = 0 Then
            vFimDia = "22:01:00"
        ElseIf IsDate(vData) = False Then
            MsgBox "Horário inválido, digite novamente no formato hh:mm:ss", vbExclamation, "Hora Inválida"
            GoTo voltar3
        ElseIf IsDate(vData) = True Then
            If CDate(vData) > vInicioDia Then
                vFimDia = vData
                vFimDia = DateAdd("n", 1, vFimDia)
            Else
                MsgBox "O horário final é inferior ao horário inicial, digite novamente.", vbExclamation, "Hora Inválida"
                GoTo voltar3
            End If
        End If
        vTempo = vInicioDia
        With adoAgenda.Recordset
            While vTempo < vFimDia
                .AddNew
                !CODVENDEDOR = vCodvendedor
                !codloja = vCodLoja
                !Data = Date
                !GradeHorarios = vTempo
                .Update
                vTempo = DateAdd("n", vIntervalo, vTempo)
            Wend
        End With
    dgrAgenda.Columns(0).Width = 920
    dgrAgenda.Columns(1).Width = 2281
    dgrAgenda.Columns(2).Width = 4395
    dgrAgenda.Refresh
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo sjksdjk
    vPodeCriarAgenda = False
    nRet = Auditar("Agenda", "Acessou sua agenda no sistema.")

Exit Sub
sjksdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo sdskj

nRet = VerificaAcesso("Agenda")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
If vCodvendedor = 0 And vCodLoja = 0 Then
        vPodeCriarAgenda = True
        If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
            vCodLoja = Form1.lojaAtual.Recordset!Codigo
            SelecionaLoja
        Else
            If MsgBox("Você desja consultar todos os funcionários de todas as lojas cadastradas?", vbYesNo, "DinnamuS - Agenda") = vbYes Then
                lbNomeLoja.Caption = "Lojas do Sistema DinnamuS."
            Else
                vCodLoja = Form1.lojaAtual.Recordset!Codigo
                SelecionaLoja
            End If
        End If
        If vCodvendedor = 0 Or lbNomeLoja.Caption = "Lojas do Sistema DinnamuS." Then
            dgrAgenda.Visible = False
            fltAdicionar.Visible = False
            fltAtualizar.Visible = False
            fltRemover.Visible = False
            lbNomeFunc.Caption = "Selecione o funcionário que se irá criar a agenda."
            fraVendedor.Width = 7215
            fraVendedor.Height = 3315
            fraVendedor.Top = 1320
            fraVendedor.Left = 1560
            CarregaFuncionario
            fraVendedor.Visible = True
            lstVendedores.SetFocus
            Exit Sub
        Else
            SelecionaFuncionario
        End If
    
        MontaAgenda
        adoClientes.RecordSource = "SELECT * FROM CLIENTES WHERE Loja=" & vCodLoja
        adoClientes.Refresh
Else
    vPodeCriarAgenda = False
    adoAgenda.RecordSource = "SELECT * FROM Agenda WHERE CodVendedor=" & vCodvendedor & " AND CodLoja=" & vCodLoja & " and Data='" & Format(Date, "mm/dd/yy") & "' ORDER BY GradeHorarios"
    adoAgenda.Refresh
    If adoAgenda.Recordset.RecordCount <= 0 Then
        If MsgBox("Você não possui agenda neste dia. Desejas montar a agenda agora?", vbYesNo, "Dia não Iniciado") = vbYes Then
            SelecionaLoja
            SelecionaFuncionario
            MontaAgenda
            adoClientes.RecordSource = "SELECT * FROM CLIENTES WHERE Loja=" & vCodLoja
            adoClientes.Refresh
        Else
            Unload Me
        End If
    Else
        SelecionaFuncionario
        SelecionaLoja
        adoClientes.RecordSource = "SELECT * FROM CLIENTES WHERE Loja=" & vCodLoja
        adoClientes.Refresh
    End If
End If
dgrAgenda.Columns(0).Width = 920
dgrAgenda.Columns(1).Width = 2281
dgrAgenda.Columns(2).Width = 4395
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btSair_Click()
    Unload Me
End Sub

Private Sub fltAtualizar_Click()
On Error GoTo sdskj

    adoAgenda.RecordSource = "SELECT * FROM Agenda WHERE CodVendedor=0 AND CodLoja=0"
    adoAgenda.Refresh
    dgrAgenda.Refresh

    adoAgenda.RecordSource = "SELECT * FROM Agenda WHERE CodVendedor=" & vCodvendedor & " AND CodLoja=" & vCodLoja & " and Data='" & Format(Date, "mm/dd/yy") & "' ORDER BY GradeHorarios"
    adoAgenda.Refresh
    dgrAgenda.Refresh

Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btSelecionar_Click()
On Error GoTo sdskj
Dim vDados As Variant

If lstVendedores.SelCount = 1 Then
    If lbNomeLoja.Caption = "Lojas do Sistema DinnamuS." Then
        vDados = Split(lstVendedores.Text, " - ", 3)
        vCodvendedor = vDados(0)
        vCodLoja = vDados(2)
    Else
        vDados = Split(lstVendedores.Text, " - ", 2)
        vCodvendedor = vDados(0)
    End If
    dgrAgenda.Visible = True
    fltAdicionar.Visible = True
    fltAtualizar.Visible = True
    fltRemover.Visible = True
    fraVendedor.Visible = False
    SelecionaLoja
    SelecionaFuncionario
    adoClientes.RecordSource = "SELECT * FROM CLIENTES WHERE Loja=" & vCodLoja
    adoClientes.Refresh
    
    adoAgenda.RecordSource = "SELECT * FROM Agenda WHERE CodVendedor=" & vCodvendedor & " AND CodLoja=" & vCodLoja & " and Data='" & Format(Date, "mm/dd/yy") & "' ORDER BY GradeHorarios"
    adoAgenda.Refresh
    
    If adoAgenda.Recordset.RecordCount <= 0 Then
        If MsgBox("O funcionário ainda não possui agenda neste dia. você deseja montar a agenda agora?", vbYesNo, "Dia não Iniciado") = vbYes Then
            MontaAgenda
        Else
            Unload Me
        End If
    Else
        dgrAgenda.Refresh
    End If
Else
    MsgBox "Selecione um vendedor.", vbInformation, "DinnamuS - Agenda"
    lstVendedores.SetFocus
End If

Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
    vCodvendedor = 0
    vCodLoja = 0
End Sub

Private Sub lstVendedores_DblClick()
    btSelecionar_Click
End Sub

Private Sub fltAdicionar_Click()
On Error GoTo sdskj
If vPodeCriarAgenda = True Then
    adoAgenda.RecordSource = "SELECT * FROM Agenda WHERE CodVendedor=0 AND CodLoja=0"
    adoAgenda.Refresh
    vCodvendedor = 0
    If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
        vCodLoja = Form1.lojaAtual.Recordset!Codigo
        SelecionaLoja
    Else
        If MsgBox("Você desja consultar todos os funcionários de todas as lojas cadastradas?", vbYesNo, "NOVA AGENDA") = vbYes Then
            lbNomeLoja.Caption = "Lojas do Sistema DinnamuS."
        Else
            vCodLoja = Form1.lojaAtual.Recordset!Codigo
            SelecionaLoja
        End If
    End If
    If vCodvendedor = 0 Or lbNomeLoja.Caption = "Lojas do Sistema DinnamuS." Then
        dgrAgenda.Visible = False
        fltAdicionar.Visible = False
        fltAtualizar.Visible = False
        fltRemover.Visible = False
        lbNomeFunc.Caption = "Selecione o fucionário que se deseja criar a agenda."
        fraVendedor.Width = 7215
        fraVendedor.Height = 3315
        fraVendedor.Top = 1320
        fraVendedor.Left = 1560
        CarregaFuncionario
        fraVendedor.Visible = True
        lstVendedores.SetFocus
        Exit Sub
    Else
        SelecionaFuncionario
    End If
    
    MontaAgenda
    adoClientes.RecordSource = "SELECT * FROM CLIENTES WHERE Loja=" & vCodLoja
    adoClientes.Refresh
Else
    MsgBox "Você não possui autorização de criar a agenda de um funcionário.", vbExclamation, "DinnamuS - Agenda"
End If
Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub fltRemover_Click()
On Error GoTo sdskj
If vPodeCriarAgenda = True Then
    If MsgBox("Você deseja apagar a agenda do funcionário " & lbNomeFunc & ", do dia " & Date, vbYesNo) = vbYes Then
        adoAgenda.RecordSource = "SELECT * FROM Agenda WHERE CodVendedor=" & vCodvendedor & " AND CodLoja=" & vCodLoja & " and Data='" & Format(Date, "mm/dd/yy") & "' ORDER BY GradeHorarios"
        adoAgenda.Refresh
        With adoAgenda.Recordset
            While Not .EOF
                adoAgenda.Recordset.Delete
                .MoveNext
            Wend
        End With
        dgrAgenda.Refresh
    End If
Else
    MsgBox "Você não possui autorização de apagar essa agenda.", vbExclamation, "DinnamuS - Agenda"
End If

Exit Sub
sdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dgrAgenda_Click()
    txNomeCliente = ""
    fraClientes.Visible = False
End Sub

Private Sub dgrAgenda_KeyPress(KeyAscii As Integer)
    If dgrAgenda.Col = 1 And KeyAscii = 13 And fraClientes.Visible = False Then
        KeyAscii = 0
        fraClientes.Visible = True
        adoClientes.RecordSource = "SELECT * FROM clientes WHERE idunico=0"
        adoClientes.Refresh
        txNomeCliente = ""
        txNomeCliente.SetFocus
    ElseIf dgrAgenda.Col = 1 Or dgrAgenda.Col = 0 Then
        KeyAscii = 0
        txNomeCliente = ""
        fraClientes.Visible = False
    End If
End Sub

Private Sub dgrAgenda_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If dgrAgenda.Col = 1 Then
        dgrAgenda.ToolTipText = IIf(IsNull(adoAgenda.Recordset!NomeCliente) = True, "", adoAgenda.Recordset!NomeCliente)
    ElseIf dgrAgenda.Col = 2 Then
        dgrAgenda.ToolTipText = IIf(IsNull(adoAgenda.Recordset!Anotacao) = True, "", adoAgenda.Recordset!Anotacao)
    End If
End Sub

Private Sub dgrClientes_Change()
    If adoClientes.Recordset.RecordCount = 0 Then
        txNomeCliente.SetFocus
    End If
End Sub

Private Sub dgrClientes_KeyUp(KeyCode As Integer, Shift As Integer)
    If adoClientes.Recordset.RecordCount = 0 Then
        KeyCode = 0
        txNomeCliente.SetFocus
    End If
End Sub

Private Sub dgrClientes_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
If KeyAscii = 13 Then
            If adoClientes.Recordset.RecordCount > 0 Then
                If adoClientes.Recordset.AbsolutePosition > 0 Then
                        adoAgenda.Recordset!NomeCliente = adoClientes.Recordset!nome
                        adoAgenda.Recordset!codcliente = adoClientes.Recordset!Codigo
                        If Not IsNull(adoClientes.Recordset!NASC) Then
                            If IsDate(adoClientes.Recordset!NASC) Then
                                If Day(Date) = Day(adoClientes.Recordset!NASC) And Month(Date) = Month(adoClientes.Recordset!NASC) Then
                                    MsgBox "Feliz Aniversário !!!!!!!"
                                    Beep
                                    Beep
                                    Beep
                                End If
                            End If
                        End If
                Else
                        adoAgenda.Recordset!nome = ""
                        adoAgenda.Recordset!Codigo = 0
                End If
                txNomeCliente = ""
                fraClientes.Visible = False
                adoAgenda.Recordset.Update
                adoAgenda.Refresh
                dgrAgenda.SetFocus
            End If
ElseIf KeyAscii = 27 Then
            txNomeCliente.Text = ""
            fraClientes.Visible = False
            dgrAgenda.SetFocus
Else
            KeyAscii = 0
            txNomeCliente.SetFocus
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txNomeCliente_Change()
    ConsultaClientes (txNomeCliente.Text)
End Sub

Private Sub txNomeCliente_KeyPress(KeyAscii As Integer)
On Error GoTo errobusca
        If KeyAscii = 13 Then
            If Len(txNomeCliente) > 0 Then
                  If adoClientes.Recordset.AbsolutePosition > 0 Then
                        adoAgenda.Recordset!NomeCliente = adoClientes.Recordset!nome
                        adoAgenda.Recordset!codcliente = adoClientes.Recordset!Codigo
                        If Not IsNull(adoClientes.Recordset!NASC) Then
                            If IsDate(adoClientes.Recordset!NASC) Then
                                If Day(Date) = Day(adoClientes.Recordset!NASC) And Month(Date) = Month(adoClientes.Recordset!NASC) Then
                                    MsgBox "Feliz Aniversário !!!!!!!"
                                    Beep
                                    Beep
                                    Beep
                                End If
                            End If
                        End If
                        adoAgenda.Refresh
                  Else
                        adoAgenda.Recordset!nome = ""
                        adoAgenda.Recordset!Codigo = 0
                  End If
            Else
                    txNomeCliente.Text = ""
                    fraClientes.Visible = False
                    dgrAgenda.SetFocus
            End If
        ElseIf KeyAscii = 27 Then
            txNomeCliente.Text = ""
            fraClientes.Visible = False
            dgrAgenda.SetFocus
        End If
Exit Sub
errobusca:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txNomeCliente_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown And adoClientes.Recordset.RecordCount > 0 Then
    dgrClientes.SetFocus
End If
End Sub

