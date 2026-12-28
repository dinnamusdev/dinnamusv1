VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form ExportaInventario 
   Caption         =   "Gerar Arquivo do Inventario"
   ClientHeight    =   2385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5130
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   5130
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Gerar Arquivo"
      Height          =   420
      Left            =   1590
      TabIndex        =   4
      Top             =   1665
      Width           =   1605
   End
   Begin Crystal.CrystalReport arquivoTXT 
      Left            =   4335
      Top             =   1755
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "RelTXTInv.rpt"
      Destination     =   2
      PrintFileType   =   2
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox destino 
      Height          =   300
      Left            =   150
      TabIndex        =   3
      Top             =   1200
      Width           =   4920
   End
   Begin MSAdodcLib.Adodc Inventario 
      Height          =   330
      Left            =   3165
      Top             =   360
      Visible         =   0   'False
      Width           =   1485
      _ExtentX        =   2619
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
      RecordSource    =   "select * from DadosInvent"
      Caption         =   "inventario"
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
   Begin MSDataListLib.DataCombo numinvent 
      Bindings        =   "GerarTXTInvetario.frx":0000
      Height          =   315
      Left            =   1170
      TabIndex        =   1
      Top             =   345
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "codigo"
      Text            =   ""
   End
   Begin VB.Label Label2 
      Caption         =   "Destino do Arquivo:"
      Height          =   180
      Left            =   105
      TabIndex        =   2
      Top             =   870
      Width           =   2880
   End
   Begin VB.Label Label1 
      Caption         =   "Inventário Nº"
      Height          =   270
      Left            =   120
      TabIndex        =   0
      Top             =   375
      Width           =   1365
   End
End
Attribute VB_Name = "ExportaInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo dlfjdk
If Len(Trim(destino)) = 0 Then
    MsgBox "Informe um destino valido!!!!", vbInformation, "Invetario"
    Exit Sub
End If

ret = arquivoTXT.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
arquivoTXT.PrintFileName = destino
arquivoTXT.SelectionFormula = "{itensinvent.codigoinventario}=" & numinvent
arquivoTXT.Action = 1

MsgBox "O Arquivo foi Gerado com sucesso no destino informado", vbInformation, "Exportar Inventario"
 Unload Me


Exit Sub
dlfjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo dfjdkjf


Inventario.RecordSource = "select * from dadosinvent where loja=" & Form1.lojaAtual.Recordset!codigo
Inventario.Refresh
Exit Sub
dfjdkjf:
MsgBox Err.Description
Resume Next
End Sub

