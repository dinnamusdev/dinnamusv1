VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form LerInventario 
   Caption         =   "Ler TXT Arquivo do Inventario"
   ClientHeight    =   4320
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5130
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   5130
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Estrutura do Arquivo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1830
      Left            =   105
      TabIndex        =   6
      Top             =   1635
      Width           =   4635
      Begin VB.TextBox CompI 
         Height          =   285
         Left            =   2130
         TabIndex        =   23
         Top             =   1470
         Width           =   600
      End
      Begin VB.TextBox CompF 
         Height          =   285
         Left            =   3030
         TabIndex        =   22
         Top             =   1470
         Width           =   600
      End
      Begin VB.TextBox LojaF 
         Height          =   285
         Left            =   3000
         TabIndex        =   20
         Top             =   1125
         Width           =   600
      End
      Begin VB.TextBox LojaI 
         Height          =   285
         Left            =   2100
         TabIndex        =   17
         Top             =   1125
         Width           =   600
      End
      Begin VB.TextBox QTF 
         Height          =   285
         Left            =   2985
         TabIndex        =   15
         Top             =   750
         Width           =   600
      End
      Begin VB.TextBox QtI 
         Height          =   285
         Left            =   2085
         TabIndex        =   12
         Top             =   750
         Width           =   600
      End
      Begin VB.TextBox barraF 
         Height          =   285
         Left            =   2985
         TabIndex        =   10
         Top             =   375
         Width           =   600
      End
      Begin VB.TextBox BarraI 
         Height          =   285
         Left            =   2085
         TabIndex        =   7
         Top             =   375
         Width           =   600
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Caption         =   "Computador"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   195
         TabIndex        =   26
         Top             =   1500
         Width           =   1650
      End
      Begin VB.Label Label13 
         Caption         =   "De"
         Height          =   270
         Left            =   1875
         TabIndex        =   25
         Top             =   1500
         Width           =   300
      End
      Begin VB.Label Label12 
         Caption         =   "A"
         Height          =   270
         Left            =   2775
         TabIndex        =   24
         Top             =   1500
         Width           =   300
      End
      Begin VB.Label Label11 
         Caption         =   "A"
         Height          =   270
         Left            =   2745
         TabIndex        =   21
         Top             =   1155
         Width           =   300
      End
      Begin VB.Label Label10 
         Caption         =   "De"
         Height          =   270
         Left            =   1845
         TabIndex        =   19
         Top             =   1155
         Width           =   300
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         Caption         =   "Loja"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   165
         TabIndex        =   18
         Top             =   1155
         Width           =   1650
      End
      Begin VB.Label Label8 
         Caption         =   "A"
         Height          =   270
         Left            =   2730
         TabIndex        =   16
         Top             =   780
         Width           =   300
      End
      Begin VB.Label Label7 
         Caption         =   "De"
         Height          =   270
         Left            =   1830
         TabIndex        =   14
         Top             =   780
         Width           =   300
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   "Quantidade"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   150
         TabIndex        =   13
         Top             =   780
         Width           =   1650
      End
      Begin VB.Label Label5 
         Caption         =   "A"
         Height          =   270
         Left            =   2730
         TabIndex        =   11
         Top             =   405
         Width           =   300
      End
      Begin VB.Label Label4 
         Caption         =   "De"
         Height          =   270
         Left            =   1830
         TabIndex        =   9
         Top             =   405
         Width           =   300
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "Codigo de Barra"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   150
         TabIndex        =   8
         Top             =   405
         Width           =   1650
      End
   End
   Begin MSComDlg.CommonDialog dialogo 
      Left            =   4320
      Top             =   3600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   300
      Left            =   4770
      TabIndex        =   5
      Top             =   1140
      Width           =   345
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Ler Arquivo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1590
      TabIndex        =   4
      Top             =   3675
      Width           =   1605
   End
   Begin VB.TextBox destino 
      Height          =   300
      Left            =   105
      TabIndex        =   3
      Top             =   1140
      Width           =   4665
   End
   Begin MSAdodcLib.Adodc Inventario 
      Height          =   330
      Left            =   3420
      Top             =   1710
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
      Bindings        =   "LeTXTInvetario.frx":0000
      Height          =   315
      Left            =   3480
      TabIndex        =   1
      Top             =   315
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "codigo"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc ItensInventario 
      Height          =   330
      Left            =   3720
      Top             =   2160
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
      RecordSource    =   "select * from ItensInvent where idunico=null"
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
   Begin MSAdodcLib.Adodc Produtos 
      Height          =   330
      Left            =   3720
      Top             =   2520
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
      RecordSource    =   "select * from ItensInvent where idunico=null"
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
   Begin VB.Label Label2 
      Caption         =   "Arquivo de Origem:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   195
      TabIndex        =   2
      Top             =   945
      Width           =   2880
   End
   Begin VB.Label Label1 
      Caption         =   "Incluir Dados do Arquivo Inventario Nº"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   120
      TabIndex        =   0
      Top             =   375
      Width           =   3960
   End
End
Attribute VB_Name = "LerInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
4 On Error GoTo dlfjdk
If Len(Trim(destino)) = 0 Or Len(Trim(numinvent)) = 0 Then
    MsgBox "Paramentros invalidos. Favor verificar!!!!", vbInformation, "Inventario"
    Exit Sub
End If
ItensInventario.Refresh

nHandle = FreeFile
Open destino For Binary Access Read As #nHandle
nLin = 0
While Not EOF(nHandle)
      cLinhaLida = LerLinhas(nHandle)
      If Len(Trim(cLinhaLida)) > 1 Then
        AdicionaAoInventario (cLinhaLida)
        nLin = nLin + 1
      End If
Wend
Close nHandle
 
 
 
MsgBox "Foram Lidas " & nLin & " Linha(s) do Arquivo de origem no Local Informado", vbInformation, "Ler Inventario"
Unload Me


Exit Sub
dlfjdk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub AdicionaAoInventario(cLinha As String)

On Error GoTo dkjdkfj

aCampos = SeparaDados(cLinha)



produtos.RecordSource = "select itensgradeproduto.chaveunica , cadproduto.nome from cadproduto inner join itensgradeproduto on cadproduto.chaveunica = itensgradeproduto.codigo where itensgradeproduto.codbarraint ='" & aCampos(0) & "' and cadproduto.loja=" & aCampos(2)
produtos.Refresh

If produtos.Recordset.RecordCount > 0 Then
    
   With ItensInventario.Recordset
        .AddNew
        !codigoinventario = numinvent
        !Loja = aCampos(2)
        !codigo = produtos.Recordset!CHAVEUNICA
        !descricao = produtos.Recordset!nome
        !qt = aCampos(1)
        !computador = aCampos(3)
        !codigobarra = aCampos(0)
        .Update
   End With
End If


Exit Sub
dkjdkfj:

MsgBox Err.Description
Resume Next
End Sub

Function SeparaDados(cLinha As String) As Variant

On Error GoTo akjaks

cCodigoBarra = Trim(Mid(cLinha, BarraI, barraF))
cQuantidade = Trim(Mid(cLinha, QtI, QTF - QtI))
cLoja = Trim(Mid(cLinha, LojaI, LojaF - LojaI))
cComputador = Trim(Mid(cLinha, CompI, CompF - CompI))

SeparaDados = Array(cCodigoBarra, cQuantidade, cLoja, cComputador)

Exit Function
akjaks:
MsgBox Err.Description
Resume Next
End Function
Private Sub Command2_Click()
dialogo.ShowOpen
destino = dialogo.filename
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

