VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form EtiquetaCliente 
   Caption         =   "Etiquetas de Carta"
   ClientHeight    =   1920
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form4"
   ScaleHeight     =   1920
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin MSMask.MaskEdBox datai 
      Height          =   315
      Left            =   1800
      TabIndex        =   4
      Top             =   840
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo cliente 
      Bindings        =   "etiquetasclientes.frx":0000
      Height          =   315
      Left            =   720
      TabIndex        =   3
      Top             =   120
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   585
      Left            =   1620
      TabIndex        =   1
      Top             =   1305
      Width           =   1635
   End
   Begin Crystal.CrystalReport cobranca 
      Left            =   2310
      Top             =   1410
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "etiquetacliente.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc clientes 
      Height          =   435
      Left            =   780
      Top             =   5145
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
      Height          =   435
      Left            =   2475
      Top             =   5160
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
      Left            =   2160
      TabIndex        =   2
      Top             =   1320
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   315
      Left            =   3150
      TabIndex        =   7
      Top             =   855
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label Label3 
      Caption         =   "Ate"
      Height          =   255
      Left            =   2865
      TabIndex        =   6
      Top             =   885
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "Aniversariantes do Dia"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Cliente"
      Height          =   180
      Left            =   105
      TabIndex        =   0
      Top             =   165
      Width           =   570
   End
End
Attribute VB_Name = "EtiquetaCliente"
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
             
               DataI.SetFocus
               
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

Private Sub cliente_LostFocus()
            If Len(Trim(cliente)) = 0 Then
                cliente = "TODOS"
            End If
End Sub

Private Sub Command1_Click()
On Error GoTo sdsjdk

ret = cobranca.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
cobranca.WindowState = crptMaximized
 
 
If cliente = "TODOS" Then
 
   cobranca.SelectionFormula = "{clientes.loja}=" & Form1.lojaAtual.Recordset!codigo & "  and MONTH({clientes.nasc}) >=" & Month(DataI) & " AND DAY({CLIENTES.NASC})>=" & Day(DataI) & "AND MONTH({clientes.nasc}) <=" & Month(DataF) & " AND DAY({CLIENTES.NASC})<=" & Day(DataF)
Else
   cobranca.SelectionFormula = "{clientes.codigo}=" & codigo & " and {clientes.loja}=" & Form1.lojaAtual.Recordset!codigo & "  and MONTH({clientes.nasc}) >=" & Month(DataI) & " AND DAY({CLIENTES.NASC})>=" & Day(DataI) & "AND MONTH({clientes.nasc}) <=" & Month(DataF) & " AND DAY({CLIENTES.NASC})<=" & Day(DataF)
   
End If
 



cobranca.RetrieveDataFiles
cobranca.PrintReport


Exit Sub
sdsjdk:
MsgBox Err.Description

End Sub

Private Sub Text2_Change()

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

   
End If


End Sub

Private Sub dataf_GotFocus()
DataF.SelStart = 0
DataF.SelLength = Len(DataF)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If
End Sub

Private Sub datai_GotFocus()
DataI.SelStart = 0
DataI.SelLength = Len(DataI)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    DataF.SetFocus
End If
End Sub

Private Sub Form_Activate()

nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

clientes.Refresh
cliente.SetFocus
End Sub

