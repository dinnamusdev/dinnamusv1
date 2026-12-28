VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form abrircaixa 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Caixa DinnamuS"
   ClientHeight    =   6930
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7020
   ForeColor       =   &H00000000&
   Icon            =   "abrircaixa.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6930
   ScaleWidth      =   7020
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "abrircaixa.frx":1E5A
      Height          =   4365
      Left            =   120
      TabIndex        =   12
      Top             =   1440
      Width           =   6720
      _ExtentX        =   11853
      _ExtentY        =   7699
      _Version        =   393216
      BackColor       =   12648447
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "SALDO ATUAL PARA ABERTURA DO CAIXA << F5 >>"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Tipo"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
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
            Locked          =   -1  'True
            ColumnWidth     =   4545,071
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   1454,74
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DBEDF2&
      Height          =   615
      Left            =   120
      TabIndex        =   8
      Top             =   720
      Width           =   6735
      Begin MSDataListLib.DataCombo ObCaixaAtual 
         Bindings        =   "abrircaixa.frx":1E6E
         Height          =   315
         Left            =   1335
         TabIndex        =   9
         Top             =   200
         Width           =   2670
         _ExtentX        =   4710
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         BackStyle       =   0  'Transparent
         Caption         =   "Caixa | F2 |"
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
         Height          =   270
         Left            =   120
         TabIndex        =   11
         Top             =   200
         Width           =   1140
      End
      Begin VB.Label lbStatus 
         Alignment       =   2  'Center
         BackColor       =   &H00DFFFFE&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "<<< Caixa Aberto >>>"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   315
         Left            =   4080
         TabIndex        =   10
         Top             =   200
         Visible         =   0   'False
         Width           =   2535
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Dia"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4815
      TabIndex        =   6
      Top             =   100
      Width           =   2040
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   315
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "DD/MM/YYYY"
         PromptChar      =   "_"
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Operador"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   4
      Top             =   100
      Width           =   4575
      Begin VB.TextBox caixa 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   320
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   240
         Width           =   4335
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Sair | Esc |"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   775
      Left            =   5520
      Picture         =   "abrircaixa.frx":1E8A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5970
      Width           =   1095
   End
   Begin VB.CommandButton btFechar 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Fechar | F4 |"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   775
      Left            =   1695
      Picture         =   "abrircaixa.frx":2A8C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5970
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Abrir | F3 |"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   775
      Left            =   360
      Picture         =   "abrircaixa.frx":38EA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   5970
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   330
      Left            =   1440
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc plano 
      Height          =   330
      Left            =   960
      Top             =   1920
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
      RecordSource    =   "select * from planodecontas where codigo=null"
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   330
      Left            =   1035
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from abrircaixa where codigo=null"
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
   Begin MSAdodcLib.Adodc Objetoscaixas 
      Height          =   345
      Left            =   1035
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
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
      RecordSource    =   "select * from caixas"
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
   Begin VB.Label Label5 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   945
      Left            =   120
      TabIndex        =   3
      Top             =   5880
      Width           =   6720
   End
End
Attribute VB_Name = "abrircaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private CodObjetoCaixa As Integer
Private vNomeUsuarioCheckout As String
Private PularAtivacao As Boolean
Public LiberaAberturaCaixa As Boolean

Private Sub Form_Activate()
On Error GoTo sdskdjsk
    If PularAtivacao <> True Then
        nRet = VerificaAcesso(Me.Name)
        If nRet = 0 Then
            PularAtivacao = True
            LiberarComSenha.vLiberaAberturaCaixa = "S"
            LiberarComSenha.Show 1
            If LiberaAberturaCaixa <> True Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
        End If
        
        Form1.Caption = Me.Caption
        Form1.Refresh
        caixa = vNomeUsuario
        plano.Refresh

        MaskEdBox1 = Date
        
        Objetoscaixas.RecordSource = "select * from caixas where loja=" & Form1.lojaAtual.Recordset!Codigo & " AND Status='A'"
        Objetoscaixas.Refresh
        With Objetoscaixas.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                    DatPrimaryRS.RecordSource = "SELECT * FROM caixas WHERE ControleCx='" & !controlecx & "' and OperadorCX='" & CodOperadorCaixa & "'"
                    DatPrimaryRS.Refresh
                    If DatPrimaryRS.Recordset.RecordCount = 1 Then
                        CalculaSaldoCaixa CInt(CodOperadorCaixa), !Codigo, !controlecx
                        ObCaixaAtual.Text = Trim(Objetoscaixas.Recordset!nome)
                        CodObjetoCaixa = Objetoscaixas.Recordset!Codigo
                        ObCaixaAtual.Enabled = False
                        DataGrid1.Refresh
                        .MoveLast
                        .MoveNext
                    ElseIf DatPrimaryRS.Recordset.RecordCount > 1 Then
                        MsgBox "O operador de caixa " & CodOperadorCaixa & " possui mais de um caixa aberto. por favor informe o gerente."
                        Unload Me
                    Else
                        .MoveNext
                    End If
                Wend
                btFechar.SetFocus
             End If
        End With

        Objetoscaixas.RecordSource = "select * from caixas where loja=" & Form1.lojaAtual.Recordset!Codigo
        Objetoscaixas.Refresh
        With Objetoscaixas.Recordset
             If .RecordCount = 0 Then
                 MsgBox "Não Existe nenhum Caixa Cadastrado para executar esta Operação de Abertura." & vbCrLf & "Favor ir em Cadastro/Caixa para efetuar o cadastro. Agradecido", vbInformation
                 Unload Me
                 Exit Sub
             ElseIf .RecordCount > 0 And ObCaixaAtual.Enabled = True Then
                 .MoveFirst
                 ObCaixaAtual = !nome
                 CodObjetoCaixa = !Codigo
                 ObCaixaAtual.SelLength = Len(ObCaixaAtual)
                 ObCaixaAtual.SetFocus
             End If
        End With
    End If
Exit Sub
sdskdjsk:
MsgBox Err.Description & " - Form.Activate"
Resume Next
End Sub


Private Sub IniciaNovoCaixa()
On Error GoTo sksjdk
    
    With plano.Recordset
         plano.RecordSource = "select * from planodecontas where conta like '1%' and origem = 'A' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
         plano.Refresh
         If plano.Recordset.RecordCount > 0 Then
            plano.Recordset.MoveFirst
            While Not plano.Recordset.EOF
                      abrir.Recordset.AddNew
                      abrir.Recordset!Data = Date
                      abrir.Recordset!Hora = Time
                      abrir.Recordset!conta = plano.Recordset!conta
                      abrir.Recordset!descricao = plano.Recordset!descricao
                      abrir.Recordset!valor = 0
                      abrir.Recordset!confirmado = "N"
                      abrir.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                      abrir.Recordset!CODCAIXA = CodOperadorCaixa
                      abrir.Recordset!objetoCAIXA = CodObjetoCaixa
                      abrir.Recordset.Update
                      plano.Recordset.MoveNext
            Wend
            ObCaixaAtual.Enabled = False
            DataGrid1.Columns(1).Locked = False
            abrir.Recordset.MoveFirst
            DataGrid1.SetFocus
         End If
    End With

Exit Sub
sksjdk:
MsgBox Err.Description & " - IniciaNovoCaixa"
Resume Next
End Sub

Function RetornaControleCX(Operador_Caixa As Integer, Obj_Caixa As Integer) As String

On Error GoTo skdjskdjs
    
    Dim vCodigo As String
    vCodigo = CStr(Form1.lojaAtual.Recordset!Codigo) & CStr(Operador_Caixa) & CStr(Obj_Caixa) & CStr(Day(Date)) & CStr(Month(Date)) & Right(CStr(Year(Date)), 2) & CStr(Hour(Time)) & CStr(Minute(Time)) & CStr(Second(Time))
    RetornaControleCX = vCodigo
    
Exit Function
skdjskdjs:
MsgBox Err.Description & " - RetornaControleCX"
Resume Next
End Function

Private Sub CalculaSaldoCaixa(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_Controle_Caixa As String)
On Error GoTo sksjdk

           abrir.RecordSource = "select codigo, descricao, data, abertura, sangria, reforco, recebimento, pagamento, fechamento AS Valor, loja, CONTA, codcaixa, ObjetoCaixa, ControleCx from saldocaixa where ControleCx='" & Cod_Controle_Caixa & "'"
           abrir.Refresh
           With abrir.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                End If
                While Not .EOF
                       .Delete
                       .MoveNext
                Wend
           End With
           
           plano.Refresh
           With plano.Recordset
                plano.RecordSource = "select * from planodecontas where conta like '1%' and origem = 'A' and loja=" & Form1.lojaAtual.Recordset!Codigo
                plano.Refresh
                If plano.Recordset.RecordCount > 0 Then
                   plano.Recordset.MoveFirst
                   nTotalGeral = 0
                   While Not plano.Recordset.EOF
                             abrircaixa.Refresh
                             abrir.Recordset.AddNew
                             abrir.Recordset!Data = MaskEdBox1
                             abrir.Recordset!conta = plano.Recordset!conta
                             abrir.Recordset!CODCAIXA = Operador_Caixa
                             abrir.Recordset!objetoCAIXA = Obj_Caixa
                             abrir.Recordset!descricao = plano.Recordset!descricao
                             
                             DatPrimaryRS.RecordSource = "select sum(valor) as TotalAbertura from caixa where conta='" & plano.Recordset!conta & "' and tipo='Entrada' and inicio='S' and ControleCx='" & Cod_Controle_Caixa & "'"
                             DatPrimaryRS.Refresh
                             nTotalAbertura = IIf(IsNull(DatPrimaryRS.Recordset!totalabertura), 0, DatPrimaryRS.Recordset!totalabertura)
                             
                             If abrir.Recordset!conta = "1.1" Then
                                DatPrimaryRS.RecordSource = "select sum(valor) as Totalsangria from caixa WHERE conta NOT LIKE '1%' AND tipo = 'Saída' AND INICIO = 'P' and ControleCx='" & Cod_Controle_Caixa & "'"
                                DatPrimaryRS.Refresh
                                nTotalSangria = IIf(IsNull(DatPrimaryRS.Recordset!Totalsangria), 0, DatPrimaryRS.Recordset!Totalsangria)
                                
                                DatPrimaryRS.RecordSource = "select sum(valor) as Totalreforco from caixa WHERE conta NOT LIKE '1%' AND tipo = 'Entrada' AND INICIO = 'P' and ControleCx='" & Cod_Controle_Caixa & "'"
                                DatPrimaryRS.Refresh
                                nTotalReforco = IIf(IsNull(DatPrimaryRS.Recordset!Totalreforco), 0, DatPrimaryRS.Recordset!Totalreforco)
                             Else
                                nTotalSangria = 0
                                nTotalReforco = 0
                             End If
                             DatPrimaryRS.RecordSource = "select sum(valor) as TotalRecebimento from caixa where conta='" & plano.Recordset!conta & "' and tipo='Entrada' and inicio='P' and ControleCx='" & Cod_Controle_Caixa & "'"
                             DatPrimaryRS.Refresh
                             nTotalRecebimento = IIf(IsNull(DatPrimaryRS.Recordset!TotalRecebimento), 0, DatPrimaryRS.Recordset!TotalRecebimento)
                             
                             DatPrimaryRS.RecordSource = "select sum(valor) as TotalSaidaCx from caixa where conta='" & plano.Recordset!conta & "' and tipo='Saída' and inicio='P' and ControleCx='" & Cod_Controle_Caixa & "'"
                             DatPrimaryRS.Refresh
                             nTotalSaidaCX = IIf(IsNull(DatPrimaryRS.Recordset!TotalSaidaCx), 0, DatPrimaryRS.Recordset!TotalSaidaCx)
                             
                             DatPrimaryRS.RecordSource = "select sum(valor) as TotalEntCC from caixa where contrapartida='" & plano.Recordset!conta & "' and tipo='Saída' and inicio='P' and ControleCx='" & Cod_Controle_Caixa & "'"
                             DatPrimaryRS.Refresh
                             nTotalSCCCX = IIf(IsNull(DatPrimaryRS.Recordset!TotalEntCC), 0, DatPrimaryRS.Recordset!TotalEntCC)
                             
                             DatPrimaryRS.RecordSource = "select sum(valor) as TotalSaiCC from caixa where contrapartida='" & plano.Recordset!conta & "' and tipo='Entrada' and inicio='P' and ControleCx='" & Cod_Controle_Caixa & "'"
                             DatPrimaryRS.Refresh
                             nTotalECCCX = IIf(IsNull(DatPrimaryRS.Recordset!TotalsaiCC), 0, DatPrimaryRS.Recordset!TotalsaiCC)
                             
                             abrir.Recordset!controlecx = Cod_Controle_Caixa
                             abrir.Recordset!abertura = nTotalAbertura
                             abrir.Recordset!sangria = nTotalSangria
                             abrir.Recordset!reforco = nTotalReforco
                             abrir.Recordset!pagamento = nTotalSaidaCX + nTotalSCCCX
                             nSaldoConta = (nTotalRecebimento - nTotalSaidaCX) + (nTotalECCCX - nTotalSCCCX)
                             abrir.Recordset!recebimento = nTotalRecebimento - nTotalECCCX
                             nTotalGeral = nTotalGeral + abrir.Recordset!recebimento
                             abrir.Recordset!valor = (nTotalAbertura + nTotalReforco + nSaldoConta) - nTotalSangria
                             abrir.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                             abrir.Recordset.Update
                             plano.Recordset.MoveNext
                   Wend
                   DatPrimaryRS.RecordSource = "select * from caixa where codigo=null"
                   DatPrimaryRS.Refresh
                   abrir.Recordset.MoveFirst
                   Command1.SetFocus
                End If
           End With
Exit Sub
sksjdk:
MsgBox Err.Description & " - CalculaSaldoCaixa"
Resume Next
End Sub

Function AbreCaixaNovo(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_ControleCX As String) As Boolean
On Error GoTo skdjskdjs
    AbreCaixaNovo = False
    DatPrimaryRS.RecordSource = "select * from caixa where codigo is null"
    DatPrimaryRS.Refresh
    With abrir.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
           While Not .EOF
                     If !confirmado = "N" Then
                         DatPrimaryRS.Recordset.AddNew
                     Else
                         DatPrimaryRS.RecordSource = "select * from caixa where conta='" & !conta & "' and inicio='S' and data='" & Format(Date, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and tipo='Entrada' and codcaixa=" & CodOperadorCaixa
                         DatPrimaryRS.Refresh
                     End If
                     DatPrimaryRS.Recordset!conta = !conta
                     DatPrimaryRS.Recordset!descricao = !descricao & "(Abertura)"
                     DatPrimaryRS.Recordset!TIPO = "Entrada"
                     DatPrimaryRS.Recordset!Data = Date
                     DatPrimaryRS.Recordset!valor = !valor
                     DatPrimaryRS.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                     DatPrimaryRS.Recordset!valor = !valor
                     DatPrimaryRS.Recordset!inicio = "S"
                     DatPrimaryRS.Recordset!objetoCAIXA = Obj_Caixa
                     Form1.CODCAIXA = Obj_Caixa 'Torna disponivel para todo o programa
                     DatPrimaryRS.Recordset!CODCAIXA = Operador_Caixa
                     DatPrimaryRS.Recordset!controlecx = Cod_ControleCX
                     DatPrimaryRS.Recordset.Update
                     abrir.Recordset!confirmado = "S"
                     abrir.Recordset!controlecx = Cod_ControleCX
                     abrir.Recordset!TipoOperacao = "A"
                     abrir.Recordset.Update
                     !objetoCAIXA = Obj_Caixa
                     .Update
                     .MoveNext
           Wend
           .MoveFirst
        End If
        Objetoscaixas.Recordset!controlecx = Cod_ControleCX
        Objetoscaixas.Recordset!status = "A"
        Objetoscaixas.Recordset!OperadorCX = Operador_Caixa
        Objetoscaixas.Recordset.Update
        
        
        If vECF = "NCR" Then
            If MsgBox("Você deseja Iniciar o Dia da impressora ECF", vbInformation + vbYesNo, "DinnamuS") = vbYes Then
                nRet2 = NCR_AbrePortaSerial()
                nRet3 = NCR_AbreDia()
            End If
        Else
            Form1.LeituraX
        End If
    
    End With

    AbreCaixaNovo = True
    
Exit Function
skdjskdjs:
MsgBox Err.Description & " - AbreCaixaNovo"
Resume Next

ErroIF:
MsgBox "Erro ao abrir o dia na impressora fiscal. " & Err.Description
Resume Next
End Function

Function ReabreCaixa(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_ControleCX As String) As Boolean
On Error GoTo skdjskdjs
Dim vUltimaData As Date

    ReabreCaixa = False
    
    With abrir.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           vUltimaData = !Data
           While Not .EOF
                     DatPrimaryRS.RecordSource = "select * from caixa where codigo is null"
                     DatPrimaryRS.Refresh
                     DatPrimaryRS.Recordset.AddNew
                     DatPrimaryRS.Recordset!conta = !conta
                     DatPrimaryRS.Recordset!descricao = !descricao & "(Abertura)"
                     DatPrimaryRS.Recordset!TIPO = "Entrada"
                     DatPrimaryRS.Recordset!Data = Date
                     DatPrimaryRS.Recordset!valor = !valor
                     DatPrimaryRS.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                     DatPrimaryRS.Recordset!valor = !valor
                     DatPrimaryRS.Recordset!inicio = "S"
                     DatPrimaryRS.Recordset!objetoCAIXA = Obj_Caixa
                     DatPrimaryRS.Recordset!CODCAIXA = Operador_Caixa
                     DatPrimaryRS.Recordset!controlecx = Cod_ControleCX
                     DatPrimaryRS.Recordset.Update
                     
                     DatPrimaryRS.RecordSource = "select * from abrircaixa where codigo is null"
                     DatPrimaryRS.Refresh
                     DatPrimaryRS.Recordset.AddNew
                     DatPrimaryRS.Recordset!Data = Date
                     DatPrimaryRS.Recordset!Hora = Time
                     DatPrimaryRS.Recordset!conta = !conta
                     DatPrimaryRS.Recordset!descricao = !descricao
                     DatPrimaryRS.Recordset!valor = !valor
                     DatPrimaryRS.Recordset!TipoOperacao = "A"
                     DatPrimaryRS.Recordset!confirmado = "S"
                     DatPrimaryRS.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                     DatPrimaryRS.Recordset!CODCAIXA = Operador_Caixa
                     DatPrimaryRS.Recordset!objetoCAIXA = Obj_Caixa
                     DatPrimaryRS.Recordset!controlecx = Cod_ControleCX
                     DatPrimaryRS.Recordset.Update
                     .MoveNext
           Wend
           .MoveFirst
        End If
        Form1.CODCAIXA = Obj_Caixa 'Torna disponivel para todo o programa
        Objetoscaixas.Recordset!controlecx = Cod_ControleCX
        Objetoscaixas.Recordset!status = "A"
        Objetoscaixas.Recordset!OperadorCX = Operador_Caixa
        Objetoscaixas.Recordset.Update
        
        ReabreCaixa = True
        
        Form1.Carrega_Informacoes_ECF (Operador_Caixa)
        
        If vECF = "NCR" Then
            If NCR_StatusOperacional("1") Like "*DIA_FECHADO*" Then
                nRet2 = NCR_AbrePortaSerial()
                nRet3 = NCR_AbreDia()
            Else
                Form1.LeituraX
            End If
        Else
            Form1.LeituraX
        End If
    
    End With

Exit Function
skdjskdjs:
MsgBox Err.Description & " - ReabreCaixa"
Resume Next
ErroIF:
MsgBox "Erro ao abrir o dia na impressora fiscal. " & Err.Description
Resume Next
End Function

Function FechaCaixa(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_ControleCX As String) As Boolean
On Error GoTo skdjskdjs
    Dim vValorCaixa As Currency

    FechaCaixa = False
    
    If Operador_Caixa <> abrir.Recordset!CODCAIXA Then
        MsgBox "Apenas o operador que iniciou o caixa " & ObCaixaAtual & " pode encerrar esse caixa.", vbInformation, "DinnamuS - Caixa"
        Exit Function
    End If
    
    DatPrimaryRS.RecordSource = "SELECT * FROM abrircaixa WHERE codigo IS NULL"
    DatPrimaryRS.Refresh
    
    With abrir.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                    vValorCaixa = !valor
                    If Trim(!conta) <> "1.1" And Val(!valor) > 0 Then
                        If MsgBox("Você deseja manter os valores da conta <<" & !descricao & ">> para a PRÓXIMA ABERTURA deste caixa?", vbYesNo, "DinnamuS - caixa") = vbNo Then
                            vValorCaixa = 0
                        End If
                    End If
                    DatPrimaryRS.Recordset.AddNew
                    DatPrimaryRS.Recordset!Data = Date
                    DatPrimaryRS.Recordset!Hora = Time
                    DatPrimaryRS.Recordset!conta = !conta
                    DatPrimaryRS.Recordset!descricao = !descricao
                    DatPrimaryRS.Recordset!valor = vValorCaixa
                    DatPrimaryRS.Recordset!confirmado = "S"
                    DatPrimaryRS.Recordset!TipoOperacao = "F"
                    DatPrimaryRS.Recordset!LOJA = !LOJA
                    DatPrimaryRS.Recordset!CODCAIXA = Operador_Caixa
                    DatPrimaryRS.Recordset!objetoCAIXA = Obj_Caixa
                    DatPrimaryRS.Recordset!controlecx = Cod_ControleCX
                    DatPrimaryRS.Recordset.Update
                   .MoveNext
           Wend
           .MoveFirst
        End If
        Form1.CODCAIXA = 0
        Objetoscaixas.Recordset!controlecx = Cod_ControleCX
        Objetoscaixas.Recordset!status = "F"
        Objetoscaixas.Recordset!OperadorCX = Operador_Caixa
        Objetoscaixas.Recordset.Update
   
        FechaCaixa = True
        
        Form1.Carrega_Informacoes_ECF (Operador_Caixa)
        
   End With
Exit Function
skdjskdjs:
MsgBox Err.Description & " - FechaCaixa"
Resume Next
End Function

Private Sub btFechar_Click()
On Error GoTo sksjdk

    If CodObjetoCaixa = 0 Then
       MsgBox "Não foi informado um caixa valido!!!!", vbInformation, "Abertura do Caixa"
       Exit Sub
    End If
    
    With Objetoscaixas.Recordset
         .MoveFirst
         .Find ("nome='" & ObCaixaAtual & "'")
         If Not .EOF Then
            If !status = "F" Then
               MsgBox "O caixa " & ObCaixaAtual & " já esta FECHADO!!!!", vbInformation, "Caixa DinnamuS"
               Exit Sub
            ElseIf !status = "A" Then
                If CodOperadorCaixa <> !OperadorCX Then
                    MsgBox "Apenas o operador que iniciou o caixa " & ObCaixaAtual & " pode encerrar esse caixa.", vbInformation, "DinnamuS - Caixa"
                    Exit Sub
                End If
            End If
         End If
    End With

    If MsgBox("Confirma o fechamento do caixa " & ObCaixaAtual & ", no dia " & Format(MaskEdBox1, "dd/mm/yyyy") & " com os dados Informados ? ", vbYesNo) = vbYes Then
        DatPrimaryRS.Refresh
        nRet = Auditar("FECHAR CAIXA " & ObCaixaAtual, "CAIXA DIA" & Format(MaskEdBox1, "dd/mm/yyyy") & " ÀS " & Time)
        
        Dim vControleCX As String
        vControleCX = Objetoscaixas.Recordset!controlecx
        
        If Objetoscaixas.Recordset!status = "A" Then
            If FechaCaixa(CInt(CodOperadorCaixa), CInt(CodObjetoCaixa), vControleCX) = True Then
                MsgBox "Caixa " & ObCaixaAtual.Text & " FECHADO COM SUCESSO no do Dia " & Format(MaskEdBox1, "dd/mm/yyyy") & ".", vbInformation
                Unload Me
            Else
                MsgBox "Erro ao fhechar o caixa " & ObCaixaAtual, vbInformation, "Caixa DinnamuS"
                ObCaixaAtual.SetFocus
            End If
        End If
    End If

Exit Sub
sksjdk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Command1_Click()
On Error GoTo sksjdk

If CodObjetoCaixa = 0 Then
   MsgBox "Não foi informado um caixa valido!!!!", vbInformation, "Abertura do Caixa"
   Exit Sub
End If

With Objetoscaixas.Recordset
     .MoveFirst
     .Find ("nome='" & ObCaixaAtual & "'")
     If Not .EOF Then
        If !status = "A" Then
           MsgBox "O caixa " & ObCaixaAtual & " já esta ABERTO!!!!", vbInformation, "Caixa DinnamuS"
           Exit Sub
        End If
     End If
End With

If abrir.Recordset.RecordCount <= 0 Then
    ObCaixaAtual_KeyPress (13)
End If

If MsgBox("Confirma a abertura do Caixa do dia " & Format(MaskEdBox1, "dd/mm/yyyy") & " com os dados Informados ? ", vbYesNo) = vbYes Then
    DatPrimaryRS.Refresh
    nRet = Auditar("ABRIR CAIXA " & ObCaixaAtual, "CAIXA DIA" & Format(MaskEdBox1, "dd/mm/yyyy") & " ÀS " & Time)
    
    Dim vControleCX As String
    vControleCX = RetornaControleCX(CInt(CodOperadorCaixa), CInt(CodObjetoCaixa))
    
    If ObCaixaAtual.Enabled = True And Objetoscaixas.Recordset!status = "F" Then
        If ReabreCaixa(CInt(CodOperadorCaixa), CInt(CodObjetoCaixa), vControleCX) = True Then
            MsgBox "Caixa " & ObCaixaAtual.Text & " ABERTO COM SUCESSO no do Dia " & Format(MaskEdBox1, "dd/mm/yyyy") & ". Bom trabalho", vbInformation
            Unload Me
        Else
            
        End If
    ElseIf ObCaixaAtual.Enabled = False Then
        If AbreCaixaNovo(CInt(CodOperadorCaixa), CInt(CodObjetoCaixa), vControleCX) = True Then
            MsgBox "Caixa << " & ObCaixaAtual.Text & " >> ABERTO COM SUCESSO no do Dia " & Format(MaskEdBox1, "dd/mm/yyyy") & ". Bom trabalho.", vbInformation
            Unload Me
        Else
            
        End If
    End If
End If

Exit Sub
sksjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo Erro
    Dim vMensagem As String
    If ObCaixaAtual.Enabled = False Then
        If Objetoscaixas.Recordset!status = "A" Then
            vMensagem = "Foi iniciado o processo de fechamento do caixa " & ObCaixaAtual.Text & ". Você deseja cancelalo?"
        ElseIf Objetoscaixas.Recordset!status = "F" Then
            vMensagem = "Foi iniciado o processo de abertura do caixa " & ObCaixaAtual.Text & ". Você deseja cancelalo?"
        End If
        If MsgBox(vMensagem, vbYesNo, "DinnamuS - Caixa") = vbYes Then
            With abrir.Recordset
                .MoveFirst
                While Not .EOF
                    .Delete
                    .MoveFirst
                Wend
            End With
        Else
            Exit Sub
        End If
    End If
    Unload Me
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub




Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdjk
            If KeyAscii = 13 Then
                If abrir.Recordset.RecordCount = abrir.Recordset.AbsolutePosition Then
                   KeyAscii = 0
                   Command1.SetFocus
                Else
                   SendKeys "{down}"
                End If
                
            End If
Exit Sub
dkjfdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
           If ObCaixaAtual.Enabled = True Then
           ObCaixaAtual.SetFocus
           End If
    ElseIf KeyCode = vbKeyF3 Then
           Command1_Click
    ElseIf KeyCode = vbKeyF4 Then
           btFechar_Click
    ElseIf KeyCode = vbKeyEscape Then
           Command2_Click
    End If
End Sub

Private Sub Form_Load()
    If App.PrevInstance = False Then
        DataGrid1.Enabled = False
    Else
        MsgBox "Este módulo já esta em uso.", vbExclamation, "DinnamuS - Caixa"
        End
    End If
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
KeyCode = 0
End Sub

Private Sub ObCaixaAtual_Change()
On Error GoTo Erro
With Objetoscaixas.Recordset
     .MoveFirst
     .Find ("nome='" & ObCaixaAtual & "'")
     If Not .EOF Then
        If IsNull(!status) = True Or !status = "F" Or Len(Trim(!status)) <= 0 Then
            lbStatus.Visible = True
            DataGrid1.Enabled = True
            abrir.RecordSource = "Select * from abrircaixa where codigo is null"
            abrir.Refresh
            lbStatus.ForeColor = &H0&
            lbStatus.Caption = "<<< Caixa Fechado >>>"
        ElseIf !status = "A" Then
            lbStatus.Visible = True
            DataGrid1.Enabled = False
            lbStatus.ForeColor = &HC0&
            lbStatus.Caption = "<<< Caixa Aberto >>>"
        End If
     Else
        lbStatus.Caption = " "
     End If
End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub ObCaixaAtual_KeyPress(KeyAscii As Integer)
On Error GoTo askdjaskdjak
    If KeyAscii = 13 Then
            Dim CodControleCX As String
            With Objetoscaixas.Recordset
                 .MoveFirst
                 .Find ("nome='" & ObCaixaAtual & "'")
                 If Not .EOF Then
                    If !status = "A" Then
                        MsgBox "O caixa " & ObCaixaAtual & " já esta aberto!!!!", vbInformation, "Caixa DinnamuS"
                        ObCaixaAtual.SetFocus
                        Exit Sub
                    Else
                        If IsNull(!controlecx) = False Then
                            CodControleCX = !controlecx
                            abrir.RecordSource = "Select * from abrircaixa where TipoOperacao='F' AND ControleCx='" & CodControleCX & "'"
                            abrir.Refresh
                            If abrir.Recordset.RecordCount > 0 Then
                                DataGrid1.Refresh
                                abrir.Recordset.MoveFirst
                                Command1.SetFocus
                            Else
                                IniciaNovoCaixa
                            End If
                            Exit Sub
                        Else
                            IniciaNovoCaixa
                        End If
                    End If
                 End If
            End With
    End If
Exit Sub
askdjaskdjak:
MsgBox Err.Description
Resume Next
End Sub

Private Sub ObCaixaAtual_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
           ObCaixaAtual.SetFocus
    ElseIf KeyCode = vbKeyF3 Then
           Command1_Click
    ElseIf KeyCode = vbKeyF4 Then
           btFechar_Click
    ElseIf KeyCode = vbKeyEscape Then
           Command2_Click
    End If
End Sub

Private Sub ObCaixaAtual_LostFocus()
On Error GoTo askdjaskdjak
With Objetoscaixas.Recordset
     .MoveFirst
     .Find ("nome='" & ObCaixaAtual & "'")
     If Not .EOF Then
        CodObjetoCaixa = !Codigo
     Else
        lbStatus.Caption = " "
        ObCaixaAtual = ""
        CodObjetoCaixa = 0
        Exit Sub
     End If
End With
Exit Sub
askdjaskdjak:
MsgBox Err.Description
Resume Next
End Sub

Function RetornaNomeCaixa(nObCaixaSelecionado)
On Error GoTo skdjskdjs

    With Objetoscaixas.Recordset
         .MoveFirst
         .Find ("codigo=" & nObCaixaSelecionado)
         If Not .EOF Then
            RetornaNomeCaixa = !nome
         End If
    End With

Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next
End Function
