VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form AvisoCobranca 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Aviso de Cobrança"
   ClientHeight    =   8415
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8340
   Icon            =   "AvisoCobranca.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8415
   ScaleWidth      =   8340
   StartUpPosition =   2  'CenterScreen
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   4830
      Top             =   5400
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin MSDataGridLib.DataGrid grade 
      Bindings        =   "AvisoCobranca.frx":1CFA
      Height          =   4950
      Left            =   120
      TabIndex        =   12
      Top             =   1560
      Width           =   8025
      _ExtentX        =   14155
      _ExtentY        =   8731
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
   Begin VB.CommandButton command1 
      Caption         =   "&Imprimir Carta"
      Height          =   765
      Left            =   480
      Picture         =   "AvisoCobranca.frx":1D11
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CommandButton Command9 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   6645
      Picture         =   "AvisoCobranca.frx":29A5
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00C8E4EA&
      Caption         =   "&Todos os Clientes em Atraso"
      Height          =   375
      Left            =   240
      TabIndex        =   15
      Top             =   600
      Width           =   2385
   End
   Begin VB.TextBox dias 
      Height          =   300
      Left            =   240
      TabIndex        =   13
      Top             =   240
      Width           =   705
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Consultar"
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
      Height          =   675
      Left            =   120
      TabIndex        =   7
      Top             =   6600
      Width           =   8040
      Begin VB.TextBox codigo 
         Height          =   285
         Left            =   840
         TabIndex        =   9
         Top             =   255
         Width           =   885
      End
      Begin VB.TextBox nome 
         Height          =   285
         Left            =   2400
         TabIndex        =   8
         Top             =   255
         Width           =   5535
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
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
         Height          =   210
         Left            =   120
         TabIndex        =   11
         Top             =   285
         Width           =   585
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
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
         Height          =   210
         Left            =   1800
         TabIndex        =   10
         Top             =   285
         Width           =   480
      End
   End
   Begin VB.CommandButton Command7 
      Caption         =   "&Limpar Seleção"
      Height          =   765
      Left            =   3960
      Picture         =   "AvisoCobranca.frx":35A7
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   240
      Width           =   1210
   End
   Begin VB.CommandButton Command6 
      Caption         =   "&Fichar- F2"
      Height          =   765
      Left            =   5190
      Picture         =   "AvisoCobranca.frx":44BC
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Fichar &Todos"
      Height          =   765
      Left            =   3735
      Picture         =   "AvisoCobranca.frx":52AC
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00C8E4EA&
      Caption         =   "&Débito"
      Height          =   350
      Left            =   5940
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   600
      Width           =   900
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00C8E4EA&
      Caption         =   "&Cadastro"
      Height          =   350
      Left            =   6840
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   600
      Width           =   1020
   End
   Begin VB.CommandButton Command8 
      Caption         =   "&Atualizar Historico"
      Height          =   765
      Left            =   1935
      Picture         =   "AvisoCobranca.frx":6091
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7440
      Width           =   1440
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   2760
      Picture         =   "AvisoCobranca.frx":70B1
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc clientes 
      Height          =   435
      Left            =   1575
      Top             =   3705
      Visible         =   0   'False
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   767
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
      RecordSource    =   "select codigo,nome from clientes where codigo=null ORDER BY NOME"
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
   Begin MSAdodcLib.Adodc areceber 
      Height          =   435
      Left            =   2685
      Top             =   4050
      Visible         =   0   'False
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   767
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
      RecordSource    =   "select * from areceber where codigo=null"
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
   Begin MSComDlg.CommonDialog impressora 
      Left            =   3960
      Top             =   2400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc ocorrencias 
      Height          =   330
      Left            =   3480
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
   Begin Crystal.CrystalReport cobranca 
      Left            =   3480
      Top             =   3000
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "cartacobranca1.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin Crystal.CrystalReport protocolo 
      Left            =   3360
      Top             =   2400
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "ProtocoloAvisoCobranca.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSComctlLib.ProgressBar barra 
      Height          =   390
      Left            =   120
      TabIndex        =   14
      Top             =   1200
      Width           =   8025
      _ExtentX        =   14155
      _ExtentY        =   688
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   810
      Left            =   5280
      Picture         =   "AvisoCobranca.frx":7BCB
      Top             =   225
      Width           =   2760
   End
   Begin VB.Label Label6 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   19
      Top             =   7320
      Width           =   8055
   End
   Begin VB.Label Label5 
      BackColor       =   &H00AFECF1&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   2640
      TabIndex        =   18
      Top             =   120
      Width           =   5535
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Dias em Atraso"
      Height          =   195
      Left            =   1080
      TabIndex        =   17
      Top             =   300
      Width           =   1065
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C8E4EA&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   16
      Top             =   120
      Width           =   2535
   End
End
Attribute VB_Name = "AvisoCobranca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim cRefaz As String

Private Sub Check1_Click()
cliente = ""
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dias.SetFocus
End If
End Sub

Private Sub cliente_KeyPress(KeyAscii As Integer)
On Error GoTo kjfkdjsfkd
            If KeyAscii = 13 Then
                
                If cliente Like "*#*" Then
                   clientes.RecordSource = "select CODIGO,NOME from clientes where codigo=" & Val(cliente) & " and loja=" & Form1.lojaAtual.Recordset!codigo
                Else
                   clientes.RecordSource = "select CODIGO,NOME from clientes where nome='" & cliente & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                End If
                clientes.Refresh
               
                If clientes.Recordset.RecordCount > 0 Then
                   clientes.Recordset.MoveFirst
                   cliente = clientes.Recordset!nome
                   codigo = clientes.Recordset!codigo
                End If
             
               command1.SetFocus
               
            End If
            If Not cliente Like "*#*" Then
            If KeyAscii >= 32 Then
               clientes.RecordSource = "select CODIGO,NOME from clientes where NOME LIKE '" & cliente & "%' and loja=" & Form1.lojaAtual.Recordset!codigo & " ORDER BY NOME"
               clientes.Refresh
            End If
            End If
            Exit Sub
kjfkdjsfkd:
            MsgBox Err.Description
End Sub

Private Sub Command1_Click()
cRefaz = "N"
ImprimirAvisoCobrança.Show 1
End Sub

Private Sub Text2_Change()

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

   
End If


End Sub

Private Sub Command2_Click()
On Error GoTo DFKDFKJ
If Len(Trim(dias)) > 0 Then

   clientes.RecordSource = "SELECT  clientes.codigo as Codigo,clientes.nome as Nome,  SUM(valorrestante) as [Valor Debito] , " & _
                         " Clientes.BLOQTEMP AS 'Avisar ?', CLIENTES.LOJA AS Loja , clientes.bloqueio as Bloqueio, clientes.motivo as Motivo, clientes.ultimaocorrencia as  ultimaocorrencia , clientes.CODULTIMAOCORRENCIA as CODULTIMAOCORRENCIA," & _
                         " clientes.idunico as idunico FROM  clientes INNER JOIN areceber ON clientes.codigo= areceber.codcliente AND clientes.loja=areceber.loja  WHERE areceber.situacao<>'Q' and DATEADD(d," & Val(dias) & ",areceber.dataresto) <='" & _
                         Format(Date, "mm/dd/yy") & "' and isnull(bloqueio,0) <> 1 AND CLIENTES.LOJA=" & _
                         Form1.lojaAtual.Recordset!codigo & _
                         " /*and isnull(clientes.codultimaocorrencia,0)<>10 and isnull(clientes.codultimaocorrencia,0)<>11 and " & _
                         "isnull(clientes.codultimaocorrencia,0)<>7  */GROUP BY clientes.codigo, clientes.nome , " & _
                         "clientes.bloqueio , clientes.bloqtemp, clientes.loja, clientes.bloqueio,clientes.motivo,clientes.ultimaocorrencia , clientes.CODULTIMAOCORRENCIA , clientes.idunico ORDER BY nome "
   clientes.Refresh
Else
   clientes.RecordSource = "SELECT  clientes.codigo as Codigo,clientes.nome as Nome,  SUM(valorrestante) as [Valor Debito] , " & _
                           " Clientes.BLOQTEMP AS 'Avisar ?', CLIENTES.LOJA AS Loja , clientes.bloqueio as Bloqueio, clientes.motivo " & _
                           " as Motivo, clientes.ultimaocorrencia as  ultimaocorrencia , clientes.CODULTIMAOCORRENCIA as CODULTIMAOCORRENCIA , " & _
                           " clientes.idunico as idunico FROM  clientes INNER JOIN areceber ON clientes.codigo= areceber.codcliente AND " & _
                           "clientes.loja=areceber.loja  WHERE areceber.situacao<>'Q' and areceber.dataresto <='" & Format(Date, "mm/dd/yy") & _
                           "' and isnull(bloqueio,0) <> 1 AND CLIENTES.LOJA=" & Form1.lojaAtual.Recordset!codigo & "and isnull(clientes.codultimaocorrencia,0)<>10 " & _
                           " and isnull(clientes.codultimaocorrencia,0)<>11 and isnull(clientes.codultimaocorrencia,0)<>7 GROUP BY clientes.codigo, clientes.nome " & _
                           ", clientes.bloqueio , clientes.bloqtemp, clientes.loja, clientes.bloqueio,clientes.motivo,clientes.ultimaocorrencia , clientes.CODULTIMAOCORRENCIA , clientes.idunico ORDER BY nome "
   clientes.Refresh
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
 

grade.SetFocus

   
   Exit Sub
DFKDFKJ:
   MsgBox Err.Description
   Resume Next
End Sub

Private Sub Command3_Click()
   cRefaz = "N"
 cadclientes.CODCONSULTA = clientes.Recordset!codigo
            cadclientes.Show 1
End Sub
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
 
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If

End Sub
Private Sub Command4_Click()
cRefaz = "N"
ConsultaDuplicatas.txtfields(2) = clientes.Recordset!codigo
ConsultaDuplicatas.nome = IIf(IsNull(clientes.Recordset!nome), "", clientes.Recordset!nome)
ConsultaDuplicatas.Show 1
End Sub

Private Sub Command5_Click()
On Error GoTo skdskjsd

With clientes.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  ![Avisar ?] = "Sim"
                  .Update
                  .MoveNext
        Wend
        .MoveFirst
     End If
End With

Exit Sub
skdskjsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command6_Click()
  grade_DblClick
End Sub

Private Sub Command7_Click()
On Error GoTo skdskjsd

With clientes.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  ![Avisar ?] = ""
                  .Update
                  .MoveNext
        Wend
        .MoveFirst
     End If
End With

Exit Sub
skdskjsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command8_Click()
On Error GoTo sdsjdk

 If clientes.Recordset.RecordCount = 0 Then
             Exit Sub
        End If
If MsgBox("Confirma a ATUALIZAÇÃO DO HISTORICO DO CLIENTES ?", vbYesNo, "HISTÓRIO DO CLIENTES") = vbNo Then
   Exit Sub
End If
ocorrencias.Refresh
With clientes.Recordset
       
         .MoveLast
         barra.Max = .RecordCount
         .MoveFirst
         nRegAtual = 0
         While Not .EOF
                   If ![Avisar ?] = "Sim" Then
                       With ocorrencias.Recordset
                           .AddNew
                           !idcliente = clientes.Recordset!idunico
                           !codocorrencia = 7
                           !Data = Date
                           .Update
                        End With
                        !ultimaocorrencia = Date
                        !codultimaocorrencia = 7
                        .Update
                   End If
                   nRegAtual = nRegAtual + 1
                   barra.Value = nRegAtual
                   .MoveNext
         Wend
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
 

grade.SetFocus

End With
Exit Sub

sdsjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command9_Click()
Unload Me
End Sub

Private Sub dias_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command2.SetFocus
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
 
 If cRefaz = "S" Then
    clientes.Refresh
 Else
    cRefaz = "N"
    Exit Sub
 End If

End Sub

Private Sub Form_Load()
cRefaz = "S"
End Sub

Private Sub grade_DblClick()
On Error GoTo dfkjfjk
  

   With clientes.Recordset
        If .RecordCount = 0 Then Exit Sub
        If ![Avisar ?] = "Sim" Then
            If MsgBox("Confirma a Retirada do nome do Cliente do Aviso de Cobrança?", vbYesNo, "Retirada do AVISO de Cobrança.") = vbYes Then
               ![Avisar ?] = ""
               .UpdateBatch adAffectCurrent
            End If
        Else
            If MsgBox("Confirma a INCLUSAO do Cliente no AVISO de Cobrança?", vbYesNo, "Inclusão do AVISO de Cobrança") = vbYes Then
               ![Avisar ?] = "Sim"
               .UpdateBatch adAffectCurrent
            End If
        End If
   End With

Exit Sub


dfkjfjk:
MsgBox Err.Description
Resume Next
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

Private Sub Text1_Change()

End Sub
