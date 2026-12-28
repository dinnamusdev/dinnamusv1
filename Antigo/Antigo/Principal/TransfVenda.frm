VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form TransfVenda 
   Caption         =   "Transferir Movimento"
   ClientHeight    =   6285
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9195
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form5"
   ScaleHeight     =   6285
   ScaleWidth      =   9195
   StartUpPosition =   3  'Windows Default
   Begin TabDlg.SSTab SSTab1 
      Height          =   5985
      Left            =   60
      TabIndex        =   6
      Top             =   45
      Width           =   9000
      _ExtentX        =   15875
      _ExtentY        =   10557
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Transferir Movimento"
      TabPicture(0)   =   "TransfVenda.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "dataf"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "datai"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Command1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Frame2"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "Historico de Transferencias"
      TabPicture(1)   =   "TransfVenda.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "DataGrid1"
      Tab(1).Control(1)=   "TRVenda"
      Tab(1).ControlCount=   2
      Begin VB.Frame Frame2 
         Caption         =   "Meios de Transmissão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1470
         Left            =   195
         TabIndex        =   15
         Top             =   990
         Width           =   3600
         Begin VB.OptionButton Option2 
            Caption         =   "E-mail  ( Requer Conexão Internet )"
            Height          =   225
            Left            =   120
            TabIndex        =   4
            Top             =   1050
            Width           =   3210
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Proxy ( Requer Conexão Internet )"
            Height          =   225
            Left            =   120
            TabIndex        =   3
            Top             =   660
            Value           =   -1  'True
            Width           =   3210
         End
         Begin VB.OptionButton meio1 
            Caption         =   "Disquete"
            Height          =   225
            Left            =   120
            TabIndex        =   2
            Top             =   315
            Width           =   1965
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Status da Transferencia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3000
         Left            =   135
         TabIndex        =   10
         Top             =   2715
         Width           =   5475
         Begin VB.CheckBox Passo4 
            Caption         =   "Confirmação de Recebimento do Servidor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   180
            TabIndex        =   14
            Top             =   2160
            Width           =   3855
         End
         Begin VB.CheckBox Passo3 
            Caption         =   "Enviando Arquivos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   180
            TabIndex        =   13
            Top             =   1605
            Width           =   3855
         End
         Begin VB.CheckBox passo2 
            Caption         =   "Gerando Arquivos para envio"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   180
            TabIndex        =   12
            Top             =   1035
            Width           =   3855
         End
         Begin VB.CheckBox passo1 
            Caption         =   "Filtrando Registro do Periodo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   180
            TabIndex        =   11
            Top             =   480
            Width           =   4800
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "TransfVenda.frx":0038
         Height          =   4920
         Left            =   -74850
         TabIndex        =   9
         Top             =   525
         Width           =   8460
         _ExtentX        =   14923
         _ExtentY        =   8678
         _Version        =   393216
         AllowUpdate     =   0   'False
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
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "datai"
            Caption         =   "Data Inicial"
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
            DataField       =   "dataf"
            Caption         =   "Data Final"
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
            DataField       =   "iniciado"
            Caption         =   "Iniciado(S/N)"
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
         BeginProperty Column03 
            DataField       =   "terminar"
            Caption         =   "Terminado(S/N)"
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
         BeginProperty Column04 
            DataField       =   "recebidoOK"
            Caption         =   "Recebido(S/N)"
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
               ColumnWidth     =   1365,165
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1395,213
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1454,74
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1800
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1769,953
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc TRVenda 
         Height          =   420
         Left            =   -74865
         Top             =   3270
         Visible         =   0   'False
         Width           =   1785
         _ExtentX        =   3149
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from TransferenciaVenda order by datai desc"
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
      Begin VB.CommandButton Command1 
         Caption         =   "Gerar Arquivos"
         Height          =   495
         Left            =   3360
         TabIndex        =   5
         Top             =   465
         Width           =   1695
      End
      Begin MSMask.MaskEdBox datai 
         Height          =   360
         Left            =   525
         TabIndex        =   0
         Top             =   540
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   635
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   360
         Left            =   2115
         TabIndex        =   1
         Top             =   525
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   635
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Caption         =   "De:"
         Height          =   270
         Left            =   210
         TabIndex        =   8
         Top             =   615
         Width           =   465
      End
      Begin VB.Label Label2 
         Caption         =   "Ate:"
         Height          =   270
         Left            =   1695
         TabIndex        =   7
         Top             =   615
         Width           =   465
      End
   End
   Begin Crystal.CrystalReport TR_VENDA 
      Left            =   285
      Top             =   1155
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      Destination     =   2
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileType   =   5
      PrintFileCharSepSeparator=   ";"
      EMailSubject    =   "fernandozoe@ig.com.br"
      EMailMessage    =   "teste"
      PrintFileLinesPerPage=   60
   End
End
Attribute VB_Name = "TransfVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo SDKJDFKJD
If MsgBox("Deseja iniciar o envio dos Arquivos para o Servidor Central ?", vbYesNo, "Transferencia de Vendas") = vbNo Then
   Exit Sub
   
End If
TRVenda.RecordSource = "select * from transferenciavenda where datai='" & Format(datai, "mm/dd/yy") & "'"
TRVenda.Refresh

If TRVenda.Recordset.RecordCount > 0 Then
   MsgBox "Transferencia já foi realizado . Favor verificar historico !!!", vbInformation, "Transferencia"
   SSTab1.Tab = 1
   DataGrid1.SetFocus
   
End If
With TRVenda.Recordset
      .AddNew
      !datai = datai
      !dataf = dataf
      !iniciado = "SIM"
      .Update
      cNumeroTrans = !CHAVEUNICA
End With


cCompNomeTXT = Trim(Str(Form1.lojaAtual.Recordset!Codigo)) & Trim(Str(cNumeroTrans))

cStringConsulta = "{dadosorc.data}>=#" & Format(datai, "mm/dd/yy") & "# and {dadosorc.data}<=#" & Format(dataf, "mm/dd/yy") & "#"


cRPT_DadosOrc = "TR_VENDAS.rpt"
cRPT_Itensorc = "TR_VENDAS_IT.rpt"
cRPT_PagtoOrc = "TR_VENDAS_PG.rpt"
cRPT_Parcorc = "TR_VENDAS_PC.rpt"
If meio1.Value = True Then
   cDestinoArquivos = "a:\"
   
Else
   cDestinoArquivos = CurDir()
   'cDestinoArquivos = "d:\Documents and Settings\All Users\Desktop\" 'Somente para teste
End If
passo1.Value = 1

cTXT_Dadosorc = cDestinoArquivos & "TR_DADOSORC_" & cCompNomeTXT & ".DIN"
 
cTXT_Itensorc = cDestinoArquivos & "TR_ITENSORC_" & cCompNomeTXT & ".DIN"
cTXT_Pagtoorc = cDestinoArquivos & "TR_PAGTOORC_" & cCompNomeTXT & ".DIN"
cTXT_Parcorc = cDestinoArquivos & "TR_PARCORC_" & cCompNomeTXT & ".DIN"



ret = TR_VENDA.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")

TR_VENDA.SelectionFormula = cStringConsulta
TR_VENDA.ReportFileName = cRPT_DadosOrc
TR_VENDA.PrintFileName = cTXT_Dadosorc
TR_VENDA.Action = 1

TR_VENDA.SelectionFormula = cStringConsulta
TR_VENDA.ReportFileName = cRPT_Itensorc
TR_VENDA.PrintFileName = cTXT_Itensorc
TR_VENDA.Action = 1

TR_VENDA.SelectionFormula = cStringConsulta
TR_VENDA.ReportFileName = cRPT_PagtoOrc
TR_VENDA.PrintFileName = cTXT_Pagtoorc
TR_VENDA.Action = 1

TR_VENDA.SelectionFormula = cStringConsulta
TR_VENDA.ReportFileName = cRPT_Parcorc
TR_VENDA.PrintFileName = cTXT_Parcorc
TR_VENDA.Action = 1

passo2.Value = 1

Exit Sub
SDKJDFKJD:
MsgBox Err.Description
Resume Next

End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = 8


End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = 8

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_Load()
passo1.Value = 0
passo2.Value = 0
Passo3.Value = 0
Passo4.Value = 0

datai = Date
datai.Mask = "99/99/99"
dataf = Date
dataf.Mask = "99/99/99"
dataf.SelLength = 8
dataf.SelStart = 0
End Sub

Private Sub meio1_GotFocus()
Passo3.Enabled = False
Passo4.Enabled = False
End Sub

Private Sub Option1_Click()
Passo3.Enabled = True
Passo4.Enabled = True
End Sub

Private Sub Option2_GotFocus()
Passo3.Enabled = False
Passo4.Enabled = False
End Sub
