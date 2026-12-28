VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ClientesBloqueio 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Clientes em ATRASO selecionados para o BLOQUEIO"
   ClientHeight    =   6780
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9060
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6780
   ScaleWidth      =   9060
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   8295
      Top             =   5400
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "listagem-devedores.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Imprimir"
      Height          =   870
      Left            =   7050
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   5880
      Width           =   960
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Bloquear &Atual"
      Height          =   870
      Left            =   6045
      Picture         =   "ClientesSelecionadosBloqueio.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   5865
      Width           =   960
   End
   Begin VB.TextBox tipo 
      Height          =   315
      Left            =   6135
      TabIndex        =   13
      Text            =   "dias"
      Top             =   1155
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox aviso 
      BackColor       =   &H000000FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   495
      Left            =   555
      TabIndex        =   12
      Text            =   "Montando lista de DEVEDORES, aguarde !!!!!"
      Top             =   2025
      Width           =   6375
   End
   Begin VB.CommandButton Command5 
      Caption         =   "&Fechar"
      Height          =   870
      Left            =   8025
      Picture         =   "ClientesSelecionadosBloqueio.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   5880
      Width           =   960
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Retira / Re-Inclui da Lista - < F2 >"
      Height          =   870
      Left            =   3435
      Picture         =   "ClientesSelecionadosBloqueio.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5865
      Width           =   1635
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Detalhes do &Cadastro"
      Height          =   870
      Left            =   1800
      Picture         =   "ClientesSelecionadosBloqueio.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   5865
      Width           =   1635
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Bloquear &Todos"
      Height          =   870
      Left            =   5070
      Picture         =   "ClientesSelecionadosBloqueio.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5865
      Width           =   960
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Detalhes do Débito"
      Height          =   870
      Left            =   165
      Picture         =   "ClientesSelecionadosBloqueio.frx":154A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5865
      Width           =   1635
   End
   Begin MSDataGridLib.DataGrid grade 
      Bindings        =   "ClientesSelecionadosBloqueio.frx":198C
      Height          =   5025
      Left            =   105
      TabIndex        =   0
      Top             =   45
      Width           =   8865
      _ExtentX        =   15637
      _ExtentY        =   8864
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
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
         DataField       =   ""
         Caption         =   ""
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc ARECEBER 
      Height          =   330
      Left            =   1095
      Top             =   120
      Visible         =   0   'False
      Width           =   1950
      _ExtentX        =   3440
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
      RecordSource    =   "SELECT * FROM ARECEBER WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc CLIENTES 
      Height          =   330
      Left            =   1380
      Top             =   525
      Visible         =   0   'False
      Width           =   1950
      _ExtentX        =   3440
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
      RecordSource    =   "SELECT * FROM CLIENTES WHERE CODIGO=NULL"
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Consultar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C0C0&
      Height          =   675
      Left            =   120
      TabIndex        =   2
      Top             =   5100
      Width           =   7560
      Begin VB.TextBox codigo 
         Height          =   285
         Left            =   930
         TabIndex        =   4
         Top             =   240
         Width           =   885
      End
      Begin VB.TextBox nome 
         Height          =   285
         Left            =   2595
         TabIndex        =   3
         Top             =   255
         Width           =   4590
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C0C0&
         Height          =   225
         Left            =   240
         TabIndex        =   6
         Top             =   270
         Width           =   840
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C0C0&
         Height          =   225
         Left            =   1965
         TabIndex        =   5
         Top             =   285
         Width           =   840
      End
   End
   Begin MSAdodcLib.Adodc ocorrencias 
      Height          =   330
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1950
      _ExtentX        =   3440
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
      RecordSource    =   "SELECT * FROM OcorrenciasDosClientes WHERE idunico=NULL"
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
   Begin MSAdodcLib.Adodc RegistroBloq 
      Height          =   330
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1950
      _ExtentX        =   3440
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
      RecordSource    =   "SELECT * FROM BloqueiosEfetuados"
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
   Begin VB.Label Label3 
      Height          =   1335
      Left            =   360
      TabIndex        =   11
      Top             =   1500
      Width           =   7215
   End
End
Attribute VB_Name = "ClientesBloqueio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim cRefaz As String

Private Sub codigo_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjdskj

If KeyAscii = 13 Then
   If Len(Trim(codigo)) > 0 Then
    With clientes.Recordset
        .MoveFirst
        .Find ("codigo=" & Val(codigo))
        If .EOF Then
            MsgBox "Codigo não localizado !!!", vbInformation, "Procura de Devedor"
            codigo = ""
        End If
    End With
   Else
      nome = ""
      nome.SetFocus
      
   End If

End If

Exit Sub
sdkjdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codigo_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
grade_DblClick
End If
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If

End Sub

Private Sub Command1_Click()
cRefaz = "N"
ConsultaDuplicatas.txtfields(2) = clientes.Recordset!codigo
ConsultaDuplicatas.nome = clientes.Recordset!nome
ConsultaDuplicatas.Show 1
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If
End Sub

Private Sub Command2_Click()
On Error GoTo ddkjdfkj

If MsgBox("Confirma o bloqueio dos Clientes da Relação Acima ?", vbYesNo, "CONFIRMAÇÃO DE BLOQUEIO") = vbYes Then
   cRefaz = "N"
   ProgressoBloq.tipo = "Bloqueio"
   ProgressoBloq.Show 1
   clientes.Refresh
End If


Exit Sub
ddkjdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If
End Sub

Private Sub Command3_Click()
    cRefaz = "N"
 cadclientes.CODCONSULTA = clientes.Recordset!codigo
            cadclientes.Show 1
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If
End Sub

Private Sub Command4_Click()

grade_DblClick

  

End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If
End Sub

Private Sub Command5_Click()
Unload Me
End Sub

Private Sub Command6_Click()
On Error GoTo dkjfdjk
If MsgBox("Confirma o Bloqueio do Cliente " & clientes.Recordset!nome & " ? ", vbYesNo, "Bloqueio de Clientes") = vbNo Then
   Exit Sub
End If
With clientes.Recordset
     !Bloqueio = 1
     !motivo = "Bloqueado por DEBITO. Consultar Extrato do Cliente"
     !ultimaocorrencia = Date
     !codultimaocorrencia = 1
     .Update
     nCodCliente = !idunico
     With ocorrencias.Recordset
          .AddNew
          !idcliente = nCodCliente
          !codocorrencia = 1
          !Data = Date
          .Update
     End With
     With RegistroBloq.Recordset
          If .RecordCount = 0 Then
             .AddNew
          Else
             .MoveFirst
          End If
          !Data = Date
          .Update
     End With
     
     
     clientes.Refresh
     grade.Columns(0).Width = 700
grade.Columns(1).Width = 4000
grade.Columns(2).Width = 1000
grade.Columns(2).NumberFormat = "R$###,##0.00 "
grade.Columns(2).Alignment = dbgRight
grade.Columns(3).Width = 1000
grade.Columns(3).Locked = True
grade.Columns(4).Visible = False
grade.Columns(5).Visible = False
grade.Columns(6).Visible = False
grade.Columns(7).Visible = False
grade.Columns(8).Visible = False
grade.Columns(9).Visible = False
aviso.Visible = False

grade.SetFocus


End With
Exit Sub
dkjfdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command7_Click()
LogarRelatorio CrystalReport1
CrystalReport1.ParameterFields(0) = "nDias;" & Bloqueio.dias & ";true"
CrystalReport1.Action = 1
    
End Sub

Private Sub Form_Activate()
ocorrencias.Refresh
RegistroBloq.Refresh
On Error GoTo skjsdkj

If cRefaz <> "S" Then
   cRefaz = "S"
   Exit Sub
End If
ClientesBloqueio.Refresh
If tipo = "dias" Then
   clientes.RecordSource = "SELECT  clientes.codigo as Codigo,clientes.nome as Nome,  SUM(valorrestante) as [Valor Debito] , Clientes.BLOQTEMP AS 'Bloquear ?', CLIENTES.LOJA AS Loja , clientes.bloqueio as Bloqueio, clientes.motivo as Motivo, clientes.ultimaocorrencia as  ultimaocorrencia , clientes.CODULTIMAOCORRENCIA as CODULTIMAOCORRENCIA , clientes.idunico as idunico FROM  clientes INNER JOIN areceber ON clientes.codigo= areceber.codcliente AND clientes.loja=areceber.loja  WHERE areceber.situacao<>'Q' and DATEADD(d," & Val(Bloqueio.dias) & ",areceber.dataresto) <='" & Format(Date, "mm/dd/yy") & "' and ISNULL(bloqueio,0) <> 1 AND CLIENTES.LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY clientes.codigo, clientes.nome , clientes.bloqueio , clientes.bloqtemp, clientes.loja, clientes.bloqueio,clientes.motivo,clientes.ultimaocorrencia , clientes.CODULTIMAOCORRENCIA , clientes.idunico having SUM(valorrestante)>0 ORDER BY nome "
   clientes.Refresh
Else
   clientes.RecordSource = "SELECT  clientes.codigo as Codigo,clientes.nome as Nome,  SUM(valorrestante) as [Valor Debito] , Clientes.BLOQTEMP AS 'Bloquear ?', CLIENTES.LOJA AS Loja , clientes.bloqueio as Bloqueio, clientes.motivo as Motivo, clientes.ultimaocorrencia as  ultimaocorrencia , clientes.CODULTIMAOCORRENCIA as CODULTIMAOCORRENCIA , clientes.idunico as idunico FROM  clientes INNER JOIN areceber ON clientes.codigo= areceber.codcliente AND clientes.loja=areceber.loja  WHERE areceber.situacao<>'Q' and areceber.dataresto >='" & Format(Bloqueio.datai, "mm/dd/yy") & "' and areceber.dataresto <='" & Format(Bloqueio.dataf, "mm/dd/yy") & "' and ISNULL(bloqueio,0) <> 1 AND CLIENTES.LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY clientes.codigo, clientes.nome , clientes.bloqueio , clientes.bloqtemp, clientes.loja, clientes.bloqueio,clientes.motivo,clientes.ultimaocorrencia , clientes.CODULTIMAOCORRENCIA , clientes.idunico having SUM(valorrestante)>0 ORDER BY nome "
   clientes.Refresh
End If
If clientes.Recordset.RecordCount = 0 Then
    MsgBox "Não existem informações para os dados informados", vbInformation, "SEM INFORMAÇÕES"

Unload Me
    Exit Sub
End If

grade.Columns(0).Width = 700
grade.Columns(1).Width = 4000
grade.Columns(2).Width = 1000
grade.Columns(2).NumberFormat = "R$###,##0.00 "
grade.Columns(2).Alignment = dbgRight
grade.Columns(3).Width = 1000
grade.Columns(3).Locked = True
grade.Columns(4).Visible = False
grade.Columns(5).Visible = False
grade.Columns(6).Visible = False
grade.Columns(7).Visible = False
grade.Columns(8).Visible = False
grade.Columns(9).Visible = False
aviso.Visible = False

grade.SetFocus

Exit Sub
skjsdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
cRefaz = "S"
End Sub

Private Sub Text1_Change()

End Sub

Private Sub grade_DblClick()
On Error GoTo dfkjfjk
  

   With clientes.Recordset
        If ![Bloquear ?] = "Retirado" Then
            If MsgBox("Confirma a RE-INCLUSÃO do nome do Cliente da Lista de Bloqueio ?", vbYesNo, "Re-Inclusão na Lista de Bloqueio") = vbYes Then
               ![Bloquear ?] = ""
               .UpdateBatch adAffectCurrent
            End If
        Else
            If MsgBox("Confirma a RETIRADA do nome do Cliente da Lista de Bloqueio ?", vbYesNo, "Retira da Lista de Bloqueio") = vbYes Then
               ![Bloquear ?] = "Retirado"
               .UpdateBatch adAffectCurrent
            End If
        End If
   End With

Exit Sub


dfkjfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub grade_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    codigo.SetFocus
    
End If
End Sub

Private Sub grade_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
grade_DblClick
End If
End Sub

Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo SDKJDFKJ
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If
If KeyCode = vbKeyF2 Then
grade_DblClick
End If
If KeyCode >= 32 Then
   If Len(Trim(nome)) > 0 Then
      With clientes.Recordset
           .MoveFirst
           .Find ("nome like '" & nome & "*'")  ' and loja=" & Form1.lojaAtual.Recordset!codigo)
           If .EOF Then
              MsgBox "Cliente não localizado", vbInformation, "Consulta o nome do Cliente"
              .MoveFirst
           End If
           
      End With
   End If
End If

Exit Sub
SDKJDFKJ:
MsgBox Err.Description
Resume Next

End Sub
