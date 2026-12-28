VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form VendaConvenio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Controle de Convênio"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8460
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   8460
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Imprimir"
      Height          =   645
      Left            =   5340
      Picture         =   "VendaConvenio.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   4770
      Width           =   1095
   End
   Begin VB.TextBox idunico 
      DataField       =   "IDUNICO"
      DataSource      =   "VendaConvenio"
      Height          =   315
      Left            =   195
      TabIndex        =   24
      Top             =   2190
      Visible         =   0   'False
      Width           =   705
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "VendaConvenio.frx":0102
      Height          =   1965
      Left            =   1380
      TabIndex        =   19
      Top             =   2010
      Width           =   5685
      _ExtentX        =   10028
      _ExtentY        =   3466
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Parcelamento da Compra"
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "PARCELA"
         Caption         =   "Parc."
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
         DataField       =   "VENCIMENTO"
         Caption         =   "Vencimento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "VALOR"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "SITUACAO"
         Caption         =   "Situação"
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
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1560,189
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnWidth     =   1470,047
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1440
         EndProperty
      EndProperty
   End
   Begin VB.TextBox Text2 
      DataField       =   "PARCELAS"
      DataSource      =   "VendaConvenio"
      Height          =   315
      Index           =   1
      Left            =   7800
      TabIndex        =   18
      Top             =   1410
      Width           =   555
   End
   Begin MSMask.MaskEdBox datacompra 
      DataField       =   "EMISSAO"
      DataSource      =   "VendaConvenio"
      Height          =   330
      Left            =   1905
      TabIndex        =   13
      Top             =   1350
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   582
      _Version        =   393216
      BackColor       =   16777215
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.TextBox Text2 
      Height          =   315
      Index           =   2
      Left            =   3060
      TabIndex        =   10
      Top             =   780
      Width           =   1125
   End
   Begin VB.TextBox Text2 
      DataField       =   "ASSOCIADO"
      DataSource      =   "VendaConvenio"
      Height          =   315
      Index           =   0
      Left            =   1245
      TabIndex        =   8
      Top             =   780
      Width           =   705
   End
   Begin VB.TextBox codconv 
      BackColor       =   &H00FFFFFF&
      DataField       =   "CONVENIO"
      DataSource      =   "VendaConvenio"
      Height          =   315
      Left            =   1665
      TabIndex        =   6
      Top             =   180
      Width           =   810
   End
   Begin MSDataListLib.DataCombo convAtual 
      Bindings        =   "VendaConvenio.frx":011D
      Height          =   315
      Left            =   2475
      TabIndex        =   5
      Top             =   180
      Width           =   5040
      _ExtentX        =   8890
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "DESCRICAO"
      Text            =   ""
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo"
      Height          =   645
      Left            =   480
      Picture         =   "VendaConvenio.frx":0134
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4740
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar"
      Height          =   645
      Left            =   2100
      Picture         =   "VendaConvenio.frx":0236
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4755
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar"
      Height          =   645
      Left            =   3720
      Picture         =   "VendaConvenio.frx":0338
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4740
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar"
      Height          =   645
      Left            =   6960
      Picture         =   "VendaConvenio.frx":043A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4740
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc convenio 
      Height          =   330
      Left            =   4260
      Top             =   3210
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
      RecordSource    =   "select * from convenio where codigo=null"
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
   Begin MSAdodcLib.Adodc associados 
      Height          =   330
      Left            =   4050
      Top             =   3225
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
      RecordSource    =   "select * from associado where codigo=null"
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
   Begin MSAdodcLib.Adodc VendaConvenio 
      Height          =   330
      Left            =   3015
      Top             =   3255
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
      RecordSource    =   "select * from VendaConvenio where idunico=null"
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
   Begin MSAdodcLib.Adodc ParcConvenio 
      Height          =   330
      Left            =   3750
      Top             =   2730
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
      RecordSource    =   "select * from ParcConvenio where codvenda=null"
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
   Begin MSDataListLib.DataCombo associado 
      Bindings        =   "VendaConvenio.frx":087C
      Height          =   315
      Left            =   4980
      TabIndex        =   11
      Top             =   795
      Width           =   3450
      _ExtentX        =   6085
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "NOME"
      Text            =   ""
   End
   Begin MSMask.MaskEdBox VALOR 
      DataField       =   "VALOR"
      DataSource      =   "VendaConvenio"
      Height          =   330
      Left            =   5115
      TabIndex        =   15
      Top             =   1365
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   582
      _Version        =   393216
      BackColor       =   16777215
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "VENCIMENTO"
      DataSource      =   "ParcConvenio"
      Height          =   330
      Left            =   2745
      TabIndex        =   20
      Top             =   4005
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   582
      _Version        =   393216
      BackColor       =   16777215
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox3 
      DataField       =   "VALOR"
      DataSource      =   "ParcConvenio"
      Height          =   330
      Left            =   5415
      TabIndex        =   22
      Top             =   4005
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   582
      _Version        =   393216
      BackColor       =   16777215
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc feriados 
      Height          =   330
      Left            =   2910
      Top             =   2535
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
      RecordSource    =   "select * from feriado"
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
   Begin VB.Label Label9 
      Caption         =   "Valor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4755
      TabIndex        =   23
      Top             =   4050
      Width           =   1875
   End
   Begin VB.Label Label8 
      Caption         =   "Vencimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   1470
      TabIndex        =   21
      Top             =   4035
      Width           =   1875
   End
   Begin VB.Label Label7 
      Caption         =   "Nro.Parcelas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6375
      TabIndex        =   17
      Top             =   1425
      Width           =   1875
   End
   Begin VB.Label Label6 
      Caption         =   "Valor da Compra"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3285
      TabIndex        =   16
      Top             =   1410
      Width           =   1875
   End
   Begin VB.Label Label5 
      Caption         =   "Data da Compra"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   75
      TabIndex        =   14
      Top             =   1395
      Width           =   1875
   End
   Begin VB.Label Label3 
      Caption         =   "Nome"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4305
      TabIndex        =   12
      Top             =   810
      Width           =   1245
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   900
      Left            =   -360
      Top             =   4635
      Width           =   8850
   End
   Begin VB.Label Label4 
      Caption         =   "Matrícula"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2055
      TabIndex        =   9
      Top             =   810
      Width           =   1245
   End
   Begin VB.Label Label2 
      Caption         =   "Associado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   90
      TabIndex        =   7
      Top             =   810
      Width           =   1125
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Convênio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   240
      Left            =   585
      TabIndex        =   3
      Top             =   210
      Width           =   1245
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   720
      Left            =   0
      Top             =   0
      Width           =   8415
   End
End
Attribute VB_Name = "VendaConvenio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub associado_GotFocus()
associado.BackColor = &HC0FFFF  ' AMARELO
 associado.SelStart = 0
 associado.SelLength = Len(associado)
 

End Sub

Private Sub associado_KeyPress(KeyAscii As Integer)
On Error GoTo DFKJFDKJ
If KeyAscii = 13 Then
   
      If Len(Trim(associado)) > 0 Then
         cAtual2 = associados.RecordSource
         associados.RecordSource = "SELECT * FROM ASSOCIADO WHERE nome='" & associado & "'  and convenio=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
         associados.Refresh
         With associados.Recordset
              If .RecordCount = 0 Then
                 MsgBox "Associado não cadastrado", vbInformation, "Busca do Associado"
                 Text2(0) = ""
              Else
                 Text2(2) = !MATRICULA
                 Text2(0) = !codigo
                 datacompra.SetFocus
              End If
         End With
         associados.RecordSource = cAtual2
         associados.Refresh
         
      Else
          Text2(2).SetFocus
      End If
      
   
End If


Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub associado_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
   Text2(2).SetFocus
End If
End Sub

Private Sub associado_LostFocus()
 
associado.BackColor = &HFFFFFF  ' BRANCO

End Sub

Private Sub cmdAdd_Click()
On Error GoTo dkdfkjdf
 


convatual = ""
associado = ""
Text2(2) = ""

VendaConvenio.Recordset.AddNew
 
VendaConvenio.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
VendaConvenio.Recordset!emissao = Date
VendaConvenio.Recordset!VALOR = 0

VendaConvenio.Recordset.Update
VendaConvenio.Recordset.MoveLast
 
codconv.SetFocus

Exit Sub
dkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo dkdfkjdf

 If MsgBox("Deseja excluir da Venda ?", vbYesNo, "Exclusão de Venda") = vbYes Then
    convatual = ""
    associado = ""
    Text2(2) = ""
    VendaConvenio.Recordset.Delete
    VendaConvenio.Refresh
    cmdAdd_Click
 End If

Exit Sub
dkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo dkdfkjdf
If Len(Trim(codconv)) = 0 Then
   MsgBox "Escolha um convenio Antes", vbInformation, "Gravação de Associado"
   codconv.SetFocus
   Exit Sub
End If

If IsNull(VendaConvenio.Recordset!confirmado) Then
    
   If MsgBox("Confirma a gravação do dados ?", vbYesNo, "Inclusão de Venda") = vbYes Then
      convatual = ""
      associado = ""
      Text2(2) = ""
      VendaConvenio.Recordset!confirmado = "SIM"
      VendaConvenio.Recordset.Update
      
      VendaConvenio.Recordset.MoveLast
      VendaConvenio.RecordSource = "select * from vendaconvenio where idunico=null"
      VendaConvenio.Refresh
      
      cmdAdd_Click
   Else
      VendaConvenio.RecordSource = "select * from vendaconvenio where idunico=" & idunico
      VendaConvenio.Refresh
      
      VendaConvenio.Recordset.Delete
      VendaConvenio.Refresh
      
      cmdAdd_Click
   End If
End If

Exit Sub
dkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo1_Click(Area As Integer)

End Sub

Private Sub codconv_GotFocus()
codconv.BackColor = &HC0FFFF  ' AMARELO
 



End Sub

Private Sub codconv_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdfkj

If KeyAscii = 13 Then
   If Len(Trim(codconv)) > 0 Then
      convenio.RecordSource = "select * from convenio where codigo=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      convenio.Refresh
      With convenio.Recordset
           If .RecordCount = 0 Then
              MsgBox "Convenio não encontrado!!!!", vbInformation, "Consulta de Convênio"
              codconv = 0
           Else
              convatual = !Descricao
              associados.RecordSource = "select * from associado where convenio=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
              associados.Refresh
              Text2(0).SetFocus
           End If
       End With
   Else
        convatual.SetFocus
   End If
End If


Exit Sub
dkjdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
With DATA1.Recordset
     .MoveFirst
     While Not .EOF
               associados.Recordset.AddNew
               associados.Recordset!codigo = !NRO
               associados.Recordset!nome = !nome
               associados.Recordset!MATRICULA = !MATEMP
               associados.Recordset!convenio = !empresa
               associados.Recordset!Loja = 1
               associados.Recordset.Update
               .MoveNext
               
     Wend
End With
End Sub

Private Sub codconv_LostFocus()
 
codconv.BackColor = &HFFFFFF  ' BRANCO

End Sub

Private Sub Command2_Click()
relconvenio.Show 1
End Sub

Private Sub convAtual_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdfkj

If KeyAscii = 13 Then
   convenio.RecordSource = "select * from convenio where descricao='" & (convatual) & "' and loja=" & Form1.lojaAtual.Recordset!codigo
   convenio.Refresh
   With convenio.Recordset
       If .RecordCount = 0 Then
          MsgBox "Convenio não encontrado!!!!", vbInformation, "Consulta de Convênio"
          codconv = 0
       Else
           
           codconv = !codigo
           associados.RecordSource = "select * from associado where convenio=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
           associados.Refresh
           Text2(0).SetFocus
       End If
   End With
End If


Exit Sub
dkjdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub convAtual_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo fkfgjkfg

If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
    convenio.RecordSource = "select * from convenio where descricao like '" & convatual & "%' and loja=" & Form1.lojaAtual.Recordset!codigo
    convenio.Refresh
End If


Exit Sub
fkfgjkfg:
MsgBox Err.Description
Resume Next
End Sub

Private Sub datacompra_GotFocus()
datacompra.BackColor = &HC0FFFF
datacompra.Mask = "99/99/99"
datacompra.SelStart = 0
datacompra.SelLength = 8

End Sub

Private Sub datacompra_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(datacompra) Then
      MsgBox "Informe uma data Valida !!!!", vbInformation, "Vendas de Convenio"
      Exit Sub
   End If
   VALOR.SetFocus
End If
End Sub

Private Sub datacompra_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
   associado.SetFocus
End If
End Sub

Private Sub datacompra_LostFocus()

datacompra.BackColor = &HFFFFFF
datacompra.Mask = ""
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   KeyAscii = 0
   cmdUpdate.SetFocus
End If

End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

cmdAdd.SetFocus
End Sub

Private Sub idunico_Change()
On Error GoTo dkjfdkj
 
ParcConvenio.RecordSource = "select * from parcconvenio where codvenda=" & Val(idunico)
ParcConvenio.Refresh
If Len(Trim(codconv)) > 0 Then
   convenio.RecordSource = "select * from convenio where codigo=" & Val(codconv)
   convenio.Refresh
   convatual = convenio.Recordset!Descricao
End If
If Len(Trim(Text2(0))) > 0 Then
   associados.RecordSource = "select * from associado where codigo=" & Val(Text2(0))
   associados.Refresh
   Text2(2) = associados.Recordset!MATRICULA
   associado = associados.Recordset!nome
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.BackColor = &HC0FFFF
MaskEdBox2.Mask = "99/99/99"
MaskEdBox2.SelStart = 0
MaskEdBox2.SelLength = Len(MaskEdBox2)
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 MaskEdBox3.SetFocus
End If
End Sub

Private Sub MaskEdBox2_LostFocus()
MaskEdBox2.BackColor = &HFFFFFF


End Sub

Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.BackColor = &HC0FFFF
 
MaskEdBox3.SelStart = 0
MaskEdBox3.SelLength = Len(MaskEdBox3)
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
   MaskEdBox2.SetFocus
   ParcConvenio.Recordset.MoveNext
   If ParcConvenio.Recordset.EOF Then
      ParcConvenio.Recordset.MoveFirst
      cmdUpdate.SetFocus
   End If
End If
End Sub

Private Sub MaskEdBox3_LostFocus()
MaskEdBox3.BackColor = &HC0FFFF

End Sub

Private Sub Text2_GotFocus(Index As Integer)
Text2(Index).BackColor = &HC0FFFF  ' AMARELO
Text2(Index).SelStart = 0
Text2(Index).SelLength = Len(Text2(Index))



End Sub

Private Sub Text2_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo DFKJFDKJ

If KeyAscii = 13 Then
   If Index = 0 Then
      If Len(Trim(Text2(0))) > 0 Then
         cAtual2 = associados.RecordSource
         associados.RecordSource = "SELECT * FROM ASSOCIADO WHERE CODIGO=" & Val(Text2(0)) & "  and convenio=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
         associados.Refresh
         With associados.Recordset
              If .RecordCount = 0 Then
                 MsgBox "Associado não cadastrado", vbInformation, "Busca do Associado"
                 Text2(0) = ""
              Else
                 Text2(2) = !MATRICULA
                 associado = !nome
                 datacompra.SetFocus
              End If
         End With
         associados.RecordSource = cAtual2
         associados.Refresh
      Else
          Text2(2).SetFocus
      End If
      
   ElseIf Index = 2 Then
         If Len(Trim(Text2(2))) > 0 Then
          cAtual2 = associados.RecordSource
         associados.RecordSource = "SELECT * FROM ASSOCIADO WHERE matricula='" & Text2(2) & "'  and convenio=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
         associados.Refresh
         With associados.Recordset
              If .RecordCount = 0 Then
                 MsgBox "Associado não cadastrado", vbInformation, "Busca do Associado"
                 Text2(0) = ""
              Else
                 Text2(0) = !codigo
                 associado = !nome
                 datacompra.SetFocus
              End If
         End With
         associados.RecordSource = cAtual2
         associados.Refresh
      Else
          associado.SetFocus
      End If
   ElseIf Index = 1 Then
            If Val(Text2(1)) < 1 Then
               MsgBox "Informe o número de parcelas !!!!", vbInformation, "Vendas de Convenio"
               Exit Sub
            End If
          GeraParcelas
          DataGrid1.SetFocus
   End If
End If


Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub GeraParcelas()
On Error GoTo sksjsk

         VendaConvenio.Recordset.Update
        Feriados.Refresh
         With ParcConvenio.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                           .Delete
                           .MoveNext
                 Wend
              End If
         End With
         
         
                    interv = 30
                    nTotPar = Val(Text2(1))
                    nParcela = 1
                    nParcelaNominal = CCur(VALOR) / nTotPar
                    dDataBase = datacompra
                    nDiasInt = 30
                    
                    
                    While nTotPar > 0
                          With ParcConvenio.Recordset
                                 
                                .AddNew
                                !codvenda = VendaConvenio.Recordset!idunico
                                !parcela = nParcela
                                dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                                DiaUtil = "N"
                                ESabado = "N"
                                EDomingo = "N"
                                EFeriado = "N"
                                While DiaUtil = "N"
                                       
                                           Feriados.RecordSource = "select * from feriado where diaferiado='" & Format(dDiaVencimento, "mm/dd/yyyy") & "'"
                                           Feriados.Refresh
                                           With Feriados.Recordset
                                           If .RecordCount > 0 Then
                                              .MoveFirst
                                           End If
                                                                                      
                                         
                                           
                                           
                                           If .RecordCount > 0 Then
                                              EFeriado = "S"
                                              dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                           Else
                                              EFeriado = "N"
                                           End If
                                           
                                       End With
                                       If Weekday(dDiaVencimento) = 7 Then
                                          dDiaVencimento = DateAdd("d", 2, dDiaVencimento)
                                          ESabado = "S"
                                       Else
                                          ESabado = "N"
                                       End If
                                       If Weekday(dDiaVencimento) = 1 Then
                                          dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                          EDomingo = "S"
                                       Else
                                          EDomingo = "N"
                                       End If
                                       If EFeriado = "N" And ESabado = "N" And EDomingo = "N" Then
                                           DiaUtil = "S"
                                        
                                       End If
                                       ESabado = "N"
                                       EDomingo = "N"
                                       EFeriado = "N"
                                Wend
                                
                                
                                !vencimento = dDiaVencimento
                                !VALOR = nParcelaNominal
                                !Situacao = "EM ABERTO"
                                .Update
                                nDiasInt = nDiasInt + 30
                          End With
                          nTotPar = nTotPar - 1
                          nParcela = nParcela + 1
                    Wend
         
         
         Exit Sub
sksjsk:
         MsgBox Err.Description
          Resume Next
            



End Sub




Private Sub Text2_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
   If Index = 1 Then
      VALOR.SetFocus
   ElseIf Index = 2 Then
          Text2(0).SetFocus
   ElseIf Index = 0 Then
            codconv.SetFocus
   End If
End If

End Sub

Private Sub Text2_LostFocus(Index As Integer)
 
Text2(Index).BackColor = &HFFFFFF  ' BRANCO

End Sub

Private Sub VALOR_GotFocus()
VALOR.BackColor = &HC0FFFF
VALOR.SelStart = 0
VALOR.SelLength = Len(Trim(VALOR))
End Sub

Private Sub VALOR_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Text2(1).SetFocus
   
End If
End Sub

Private Sub VALOR_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
   datacompra.SetFocus
End If
End Sub

Private Sub VALOR_LostFocus()
VALOR.BackColor = &HFFFFFF

End Sub
