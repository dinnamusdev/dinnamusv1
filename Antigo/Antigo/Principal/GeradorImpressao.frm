VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form GeradorImpressao 
   Caption         =   "Gerador de Impressão"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11595
   LinkTopic       =   "Form6"
   ScaleHeight     =   7260
   ScaleWidth      =   11595
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox teste 
      Height          =   285
      Left            =   1395
      TabIndex        =   8
      Top             =   0
      Width           =   1095
   End
   Begin VB.TextBox AJUSTE 
      DataField       =   "ajuste"
      DataSource      =   "padrao"
      Height          =   360
      Left            =   3990
      TabIndex        =   5
      Text            =   "4"
      Top             =   5910
      Width           =   1470
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Salvar Padrão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4200
      TabIndex        =   4
      Top             =   6675
      Width           =   1545
   End
   Begin VB.TextBox EspacoEntreFolha 
      DataField       =   "espaco"
      DataSource      =   "padrao"
      Height          =   360
      Left            =   1275
      TabIndex        =   2
      Text            =   "4"
      Top             =   5895
      Width           =   1470
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Visualizar Impressão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1905
      TabIndex        =   1
      Top             =   6600
      Width           =   2250
   End
   Begin VB.TextBox metadados 
      DataField       =   "DadosRelatorio"
      DataSource      =   "padrao"
      Height          =   5565
      Left            =   45
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   285
      Width           =   11790
   End
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   420
      Left            =   7155
      Top             =   3030
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   741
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosorc"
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
   Begin MSAdodcLib.Adodc parcorc 
      Height          =   420
      Left            =   9000
      Top             =   3000
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   741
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from parcorc"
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
   Begin MSAdodcLib.Adodc padrao 
      Height          =   420
      Left            =   7560
      Top             =   3030
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   741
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosrelatorio"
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
   Begin MSAdodcLib.Adodc clientes 
      Height          =   420
      Left            =   5190
      Top             =   3000
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   741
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from clientes"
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
   Begin MSAdodcLib.Adodc pagtoorc 
      Height          =   420
      Left            =   1335
      Top             =   2145
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   741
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from pagtoorc"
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
      Caption         =   "Codigo de Teste"
      Height          =   285
      Left            =   120
      TabIndex        =   7
      Top             =   15
      Width           =   2055
   End
   Begin VB.Label Label2 
      Caption         =   "AJUSTE DA IMPRESSORA"
      Height          =   420
      Left            =   2805
      TabIndex        =   6
      Top             =   5880
      Width           =   1080
   End
   Begin VB.Label Label1 
      Caption         =   "Espaço Entre Folhas"
      Height          =   420
      Left            =   45
      TabIndex        =   3
      Top             =   5910
      Width           =   1080
   End
End
Attribute VB_Name = "GeradorImpressao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo skdjskdjk

dadosorc.RecordSource = "select * from dadosorc where codigo=" & teste
dadosorc.Refresh

parcorc.RecordSource = "select * from parcorc where codigo=" & teste & " and destino='A Receber & Crediario'"
parcorc.Refresh

pagtoorc.RecordSource = "select * from pagtoorc where codigo=" & teste & " and destino='A Receber & Crediario'"
pagtoorc.Refresh


NEspacoEntreFolha = EspacoEntreFolha
Dim cCampoAtual As String
Dim cLinha   As String
nInicioCampoNovo = 0

With parcorc.Recordset
.MoveFirst
MsgBox .RecordCount
Registro = 1
While Not .EOF

For i = 1 To Len(metadados)



    cLetra = Mid(metadados, i, 1)
    If cLetra = Chr(13) Or cLetra = Chr(10) Then
       i = i + 1
       'Nova Linha
       cLinha = cLinha + vbCrLf
    Else
       If cLetra = "[" Then
          nInicioCampoNovo = 1
       ElseIf cLetra = "]" Then
              nInicioCampoNovo = 2
       End If
        
       If nInicioCampoNovo = 1 Then
          cCampoAtual = cCampoAtual & cLetra
       ElseIf nInicioCampoNovo = 2 Then
              cCampoAtual = cCampoAtual & cLetra
              
              nInicioCampoNovo = 3
              If UCase(cCampoAtual) Like "*DADOSORC*" Then
                 cLinha = cLinha & RetornaCampoDentroDoRecordSet(cCampoAtual, dadosorc.Recordset)
             ElseIf UCase(cCampoAtual) Like "*PAGTOORC*" Then
                 cLinha = cLinha & RetornaCampoDentroDoRecordSet(cCampoAtual, pagtoorc.Recordset)
              ElseIf UCase(cCampoAtual) Like "*PARCORC*" Then
                     cLinha = cLinha + CStr(RetornaCampoDentroDoRecordSet(cCampoAtual, parcorc.Recordset))
              End If
              cCampoAtual = ""
            
        Else
            cLinha = cLinha & cLetra
        End If
    End If
     
         
Next
    
 If Registro / AJUSTE = Round(Registro / AJUSTE, 0) Then
    NEspacoEntreFolha = NEspacoEntreFolha - 2
 End If
    For i = 1 To NEspacoEntreFolha
        cLinha = cLinha & " " & vbCrLf
    Next
 If Registro / AJUSTE = Round(Registro / AJUSTE, 0) Then
    NEspacoEntreFolha = 4
 End If


    .MoveNext
    Registro = Registro + 1
Wend
End With
Printer.Print cLinha
Printer.EndDoc

Exit Sub
skdjskdjk:
MsgBox Err.Description
Resume Next


End Sub

Private Sub Command2_Click()
On Error GoTo skdsakdj
padrao.Recordset.Update


Exit Sub
skdsakdj:
MsgBox Err.Description
Resume Next
End Sub
