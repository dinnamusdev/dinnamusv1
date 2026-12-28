VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form aviso 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Carta - Aviso de Cobrança ( + DE 15 dias de Atraso )"
   ClientHeight    =   2130
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5880
   Icon            =   "aviso.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2130
   ScaleWidth      =   5880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton command1 
      Caption         =   "&Imprimir"
      Height          =   765
      Left            =   4080
      Picture         =   "aviso.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   668
      Width           =   1095
   End
   Begin MSComctlLib.ProgressBar barra 
      Height          =   390
      Left            =   270
      TabIndex        =   5
      Top             =   1650
      Width           =   5505
      _ExtentX        =   9710
      _ExtentY        =   688
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Com &Protocolo de Cobrança"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   1080
      Width           =   3105
   End
   Begin MSDataListLib.DataCombo cliente 
      Bindings        =   "aviso.frx":298E
      Height          =   315
      Left            =   720
      TabIndex        =   3
      Top             =   120
      Width           =   5010
      _ExtentX        =   8837
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin Crystal.CrystalReport cobranca 
      Left            =   0
      Top             =   1560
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
   Begin VB.CheckBox Check1 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Todos os Clientes em Atraso"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   645
      Width           =   3105
   End
   Begin MSAdodcLib.Adodc clientes 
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
   Begin VB.TextBox codigo 
      Height          =   300
      Left            =   1740
      TabIndex        =   2
      Top             =   705
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSComDlg.CommonDialog impressora 
      Left            =   0
      Top             =   1560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Crystal.CrystalReport protocolo 
      Left            =   0
      Top             =   1560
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
   Begin MSAdodcLib.Adodc ocorrencias 
      Height          =   330
      Left            =   -120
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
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
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   900
      Left            =   3480
      TabIndex        =   7
      Top             =   600
      Width           =   2220
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   105
      TabIndex        =   1
      Top             =   165
      Width           =   480
   End
End
Attribute VB_Name = "aviso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_Click()
cliente = ""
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
On Error GoTo sdsjdk
If MsgBox("Confirma a emissão do AVISO DE COBRANÇA para todos os clientes a mais de 15(Quinze) dias em ATRASO ?", vbYesNo, "Aviso de Cobrança") = vbNo Then
   Exit Sub
End If
ocorrencias.Refresh
clientes.RecordSource = "SELECT  clientes.codigo as Codigo,clientes.nome as Nome,  SUM(valorrestante) as [Valor Debito] , Clientes.BLOQTEMP AS 'Bloquear ?', CLIENTES.LOJA AS Loja , clientes.bloqueio as Bloqueio, clientes.motivo as Motivo, clientes.ultimaocorrencia as  ultimaocorrencia , clientes.CODULTIMAOCORRENCIA as CODULTIMAOCORRENCIA , clientes.idunico as idunico FROM  clientes INNER JOIN areceber ON clientes.codigo= areceber.codcliente AND clientes.loja=areceber.loja  WHERE areceber.situacao<>'Q' and DATEADD(d," & 15 & ",areceber.dataresto) <='" & Date & "' and bloqueio <> 1 AND CLIENTES.LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY clientes.codigo, clientes.nome , clientes.bloqueio , clientes.bloqtemp, clientes.loja, clientes.bloqueio,clientes.motivo,clientes.ultimaocorrencia , clientes.CODULTIMAOCORRENCIA , clientes.idunico ORDER BY nome "
clientes.Refresh
With clientes.Recordset
     If .RecordCount = 0 Then
        MsgBox "Não existem clientes em debito", vbInformation, "Carta de Cobrança"
        Exit Sub
     Else
         .MoveLast
         barra.Max = .RecordCount
         .MoveFirst
         nRegAtual = 0
         While Not .EOF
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
                   nRegAtual = nRegAtual + 1
                   barra.Value = nRegAtual
                   .MoveNext
         Wend
     End If
End With


ret = cobranca.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
cobranca.WindowState = crptMaximized
datai = Date
 
If Check1.Value = 1 Then
 
   cobranca.SelectionFormula = "{areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and dateadd('d',15,{areceber.dataresto}) <=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "#"
Else
   cobranca.SelectionFormula = "{areceber.codcliente}='" & codigo & "' and {areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and dateadd('d',15,{areceber.dataresto}) <=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "#"
End If



cobranca.RetrieveDataFiles
cobranca.PrintReport


If Check2.Value = 1 Then
ret = protocolo.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
protocolo.WindowState = crptMaximized
datai = Date
 
If Check1.Value = 1 Then
 
   protocolo.SelectionFormula = "{areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and dateadd('d',15,{areceber.dataresto}) <=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "#"
Else
   protocolo.SelectionFormula = "{areceber.codcliente}='" & codigo & "' and {areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and dateadd('d',15,{areceber.dataresto}) <=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "#"
End If



protocolo.RetrieveDataFiles
protocolo.PrintReport

End If
Exit Sub
sdsjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

clientes.Refresh
End Sub

