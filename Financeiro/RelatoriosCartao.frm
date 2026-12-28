VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelatoriosCartao 
   Caption         =   "Relatorios "
   ClientHeight    =   4380
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5865
   LinkTopic       =   "Form3"
   ScaleHeight     =   4380
   ScaleWidth      =   5865
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   855
      Left            =   4440
      Picture         =   "RelatoriosCartao.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3465
      Width           =   1320
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3345
      Left            =   15
      TabIndex        =   0
      Top             =   90
      Width           =   5805
      _ExtentX        =   10239
      _ExtentY        =   5900
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Relatório de Vencimento"
      TabPicture(0)   =   "RelatoriosCartao.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label6"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label7"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label8"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lojasele"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "cartaosele"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "CARTAOCRED"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "ADM"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "dataf"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "datai"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Adodc1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Command1"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "programacao"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "admcartao"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "codadm"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "codcartao"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "codloja2"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Frame1"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).ControlCount=   18
      TabCaption(1)   =   "Programação de Pagamentos"
      TabPicture(1)   =   "RelatoriosCartao.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame2"
      Tab(1).Control(1)=   "codloja"
      Tab(1).Control(2)=   "DataCombo1"
      Tab(1).Control(3)=   "Adodc2"
      Tab(1).Control(4)=   "totais"
      Tab(1).Control(5)=   "Command3"
      Tab(1).Control(6)=   "datai2"
      Tab(1).Control(7)=   "dataf2"
      Tab(1).Control(8)=   "Label5"
      Tab(1).Control(9)=   "Label3"
      Tab(1).ControlCount=   10
      Begin VB.Frame Frame2 
         Caption         =   "Usar Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   -74865
         TabIndex        =   25
         Top             =   1455
         Width           =   1935
         Begin VB.OptionButton opVencimento2 
            Caption         =   "Vencimento"
            Height          =   300
            Left            =   180
            TabIndex        =   27
            Top             =   255
            Value           =   -1  'True
            Width           =   1575
         End
         Begin VB.OptionButton opEmissao2 
            Caption         =   "Emissão"
            Height          =   300
            Left            =   165
            TabIndex        =   26
            Top             =   570
            Width           =   1575
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Usar Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   225
         TabIndex        =   22
         Top             =   1695
         Width           =   1935
         Begin VB.OptionButton opEmissao 
            Caption         =   "Emissão"
            Height          =   300
            Left            =   165
            TabIndex        =   24
            Top             =   570
            Width           =   1575
         End
         Begin VB.OptionButton opVencimento 
            Caption         =   "Vencimento"
            Height          =   300
            Left            =   180
            TabIndex        =   23
            Top             =   255
            Value           =   -1  'True
            Width           =   1575
         End
      End
      Begin VB.TextBox codloja2 
         Height          =   285
         Left            =   705
         TabIndex        =   19
         Top             =   2925
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox codcartao 
         Height          =   285
         Left            =   1170
         TabIndex        =   18
         Top             =   2490
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox codadm 
         Height          =   285
         Left            =   960
         TabIndex        =   17
         Top             =   2280
         Visible         =   0   'False
         Width           =   975
      End
      Begin MSDataListLib.DataCombo admcartao 
         Bindings        =   "RelatoriosCartao.frx":047A
         Height          =   315
         Left            =   2280
         TabIndex        =   13
         Top             =   975
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NomeAdm"
         Text            =   ""
      End
      Begin VB.TextBox codloja 
         Height          =   285
         Left            =   -73080
         TabIndex        =   12
         Top             =   480
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "RelatoriosCartao.frx":048C
         Height          =   315
         Left            =   -74040
         TabIndex        =   10
         Top             =   840
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         Text            =   ""
      End
      Begin MSAdodcLib.Adodc Adodc2 
         Height          =   330
         Left            =   -70680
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
         RecordSource    =   "select * from lojas"
         Caption         =   "Adodc2"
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
      Begin Crystal.CrystalReport totais 
         Left            =   -73695
         Top             =   2310
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "gradestotais.rpt"
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Crystal.CrystalReport programacao 
         Left            =   615
         Top             =   2115
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "C:\saeg\progcartao.rpt"
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Imprimir"
         Height          =   855
         Left            =   -72480
         Picture         =   "RelatoriosCartao.frx":04A1
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   2055
         Width           =   1320
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Imprimir"
         Height          =   855
         Left            =   2280
         Picture         =   "RelatoriosCartao.frx":05A3
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   2280
         Width           =   1320
      End
      Begin MSAdodcLib.Adodc Adodc1 
         Height          =   330
         Left            =   1515
         Top             =   2925
         Visible         =   0   'False
         Width           =   2010
         _ExtentX        =   3545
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
         RecordSource    =   "select * from parRelatorios"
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
      Begin MSMask.MaskEdBox datai 
         Height          =   330
         Left            =   2250
         TabIndex        =   2
         Top             =   1800
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   330
         Left            =   4200
         TabIndex        =   3
         Top             =   1785
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox datai2 
         Height          =   330
         Left            =   -72885
         TabIndex        =   7
         Top             =   1575
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf2 
         Height          =   330
         Left            =   -70905
         TabIndex        =   8
         Top             =   1575
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSAdodcLib.Adodc ADM 
         Height          =   330
         Left            =   3600
         Top             =   2880
         Visible         =   0   'False
         Width           =   2010
         _ExtentX        =   3545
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
         RecordSource    =   "select * from Administradora"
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
      Begin MSAdodcLib.Adodc CARTAOCRED 
         Height          =   330
         Left            =   3600
         Top             =   2400
         Visible         =   0   'False
         Width           =   2010
         _ExtentX        =   3545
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
         RecordSource    =   "select * from Cartoes"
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
      Begin MSDataListLib.DataCombo cartaosele 
         Bindings        =   "RelatoriosCartao.frx":06A5
         Height          =   315
         Left            =   2280
         TabIndex        =   15
         Top             =   1320
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo lojasele 
         Bindings        =   "RelatoriosCartao.frx":06BE
         Height          =   315
         Left            =   2265
         TabIndex        =   20
         Top             =   630
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         Text            =   ""
      End
      Begin VB.Label Label8 
         Caption         =   "Lojas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   360
         TabIndex        =   21
         Top             =   600
         Width           =   1965
      End
      Begin VB.Label Label7 
         Caption         =   "Cartão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   360
         TabIndex        =   16
         Top             =   1320
         Width           =   1965
      End
      Begin VB.Label Label6 
         Caption         =   "Administradora"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   360
         TabIndex        =   14
         Top             =   960
         Width           =   1965
      End
      Begin VB.Label Label5 
         Caption         =   "Lojas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   -74760
         TabIndex        =   11
         Top             =   840
         Width           =   1965
      End
      Begin VB.Label Label3 
         Caption         =   "Ate"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   -71430
         TabIndex        =   9
         Top             =   1590
         Width           =   1395
      End
      Begin VB.Label Label2 
         Caption         =   "Ate"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3690
         TabIndex        =   4
         Top             =   1785
         Width           =   1395
      End
   End
   Begin Crystal.CrystalReport Relvenc 
      Left            =   1860
      Top             =   2250
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "C:\saeg\venccartao.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      FillColor       =   &H00C0FFFF&
      Height          =   990
      Left            =   -30
      Top             =   3435
      Width           =   6240
   End
End
Attribute VB_Name = "RelatoriosCartao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub admcartao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cartaosele.SetFocus
End If
End Sub

Private Sub admcartao_LostFocus()
On Error GoTo asjkjsk
If Len(Trim(admcartao)) > 0 Then
               With ADM.Recordset
                     .MoveFirst
                     .Find ("nomeadm='" & admcartao & "'")
                     If Not .EOF Then
                        codadm = !chaveunica
                     End If
                     CARTAOCRED.RecordSource = "select * from cartoes where codigoadm=" & Val(codadm)
                     CARTAOCRED.Refresh
               End With
            Else
               admcartao = "TODOS"
               codadm = 999
            End If
           
            Exit Sub
asjkjsk:
            MsgBox Err.Description
            
End Sub

Private Sub cartaosele_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   datai.SetFocus
End If
End Sub

Private Sub cartaosele_LostFocus()
On Error GoTo erororj
CARTAOCRED.Refresh
If Len(Trim(cartaosele)) > 0 Then
               With CARTAOCRED.Recordset
                     .MoveFirst
                     .Find ("nome='" & cartaosele & "'")
                     If Not .EOF Then
                        codcartao = !codigocartao
                     End If
               End With
            Else
               cartaosele = "TODOS"
               codcartao = 999
            End If
            
            Exit Sub
erororj:
            MsgBox Err.Description
            
End Sub

Private Sub Command1_Click()
   On Error GoTo erororj
            Adodc1.Refresh
            If Adodc1.Recordset.RecordCount = 0 Then
                Adodc1.Recordset.AddNew
            Else
                Adodc1.Recordset.MoveFirst
            End If
            Adodc1.Recordset!datai = datai
            Adodc1.Recordset!dataf = dataf
            Adodc1.Recordset.Update
            Adodc1.Refresh
            
         
    
    Relvenc.WindowState = crptMaximized
    
    Relvenc.ReportFileName = "venccartao.rpt"
    
    LogarRelatorio Relvenc
    
    PARDATA = "{" & cCampoFiltroData & "}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "#"
    parLoja = "{vendascartao.loja}=" & Val(codloja2)
    parAdm = "{administradora.codigoadm}=" & Val(codadm)
    parCartao = "{parcvendacartao.codigocartao}=" & Val(codcartao)
    cCampoFiltroData = IIf(opVencimento.Value, "parcvendacartao.vencimento", "vendascartao.emissao")
    If lojasele = "TODAS" Then
        If admcartao = "TODOS" Then
           If cartaosele = "TODOS" Then
                
              Relvenc.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "#"
               
           Else
               Relvenc.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {VENDASCARTAO.CODIGOCARTAO}=" & Val(codcartao)
           End If
        Else
           Relvenc.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {ADMINISTRADORA.chaveunica}=" & Val(codadm)
        End If
    Else
       If admcartao = "TODOS" Then
           If cartaosele = "TODOS" Then
              Relvenc.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {VENDASCARTAO.LOJA}=" & Val(codloja2)
           Else
               Relvenc.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {VENDASCARTAO.CODIGOCARTAO}=" & Val(codcartao) & " AND {VENDASCARTAO.LOJA}=" & Val(codloja2)
           End If
        Else
            Relvenc.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {ADMINISTRADORA.chaveunica}=" & Val(codadm) & " AND {VENDASCARTAO.LOJA}=" & Val(codloja2) & IIf(cartaosele <> "TODOS", "AND {VENDASCARTAO.CODIGOCARTAO}=" & Val(codcartao), "")
           
        End If
    End If
    
    
   'Relvenc.SelectionFormula = "{parcvendacartao.vencimento}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {parcvendacartao.vencimento}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "#"
   
    Relvenc.RetrieveDataFiles
    
    Relvenc.Action = 1
   
    
    
    
    Exit Sub
erororj:
    MsgBox Err.Description
    
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()
 On Error GoTo erororj
            If Len(Trim(DataCombo1)) = 0 Then
               DataCombo1 = "TODAS"
               codloja = 999
               
            End If
            Adodc1.Refresh
            If Adodc1.Recordset.RecordCount > 0 Then
                Adodc1.Recordset.MoveFirst
                While Not Adodc1.Recordset.EOF
                            Adodc1.Recordset.Delete
                            Adodc1.Recordset.MoveNext
                Wend
            End If
            
                nreg = 20
                While nreg > 0
                      
                      Adodc1.Recordset.AddNew
                      Adodc1.Recordset!codigo = nreg
                      Adodc1.Recordset!datai = datai2
                      Adodc1.Recordset!dataf = dataf2
                      Adodc1.Recordset!PARTEXTO1 = codloja
                      
                      Adodc1.Recordset.Update
                      nreg = nreg - 1
                Wend
            
            
            Adodc1.Refresh
            
         


    cCampoFiltroData = IIf(opVencimento.Value, "parcvendacartao.vencimento", "vendascartao.emissao")
    programacao.ReportFileName = "progcartao.rpt"
    LogarRelatorio programacao
    
    If codloja <> 999 Then
       programacao.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai2) & "/" & Day(datai2) & "/" & Year(datai2) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf2) & "/" & Day(dataf2) & "/" & Year(dataf2) & "# and {vendascartao.loja}=" & Val(codloja)
    Else
      programacao.SelectionFormula = "{" & cCampoFiltroData & "}>=#" & Month(datai2) & "/" & Day(datai2) & "/" & Year(datai2) & "# and {" & cCampoFiltroData & "}<=#" & Month(dataf2) & "/" & Day(dataf2) & "/" & Year(dataf2) & "#"
    End If
    
    
    programacao.RetrieveDataFiles
    
    programacao.Action = 1
     
    'totais.Action = 1
   
    
    
    
    Exit Sub
erororj:
    MsgBox Err.Description
    Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    datai2.SetFocus
End If
End Sub

Private Sub DataCombo1_LostFocus()
            If Len(Trim(DataCombo1)) > 0 Then
               With Adodc2.Recordset
                     .MoveFirst
                     .Find ("nome='" & DataCombo1 & "'")
                     If Not .EOF Then
                        codloja = !codigo
                     End If
               End With
            Else
               DataCombo1 = "TODAS"
               codloja = 999
            End If
End Sub

Private Sub DataCombo2_Click(area As Integer)

End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)

End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If

End Sub

Private Sub dataf2_GotFocus()
dataf2.SelStart = 0
dataf2.SelLength = Len(dataf2)
End Sub

Private Sub dataf2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Command3.SetFocus
End If
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)

End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dataf.SetFocus
End If
End Sub

Private Sub dtVenCartao_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub

Private Sub datai2_GotFocus()
datai2.SelStart = 0
datai2.SelLength = Len(datai2)

End Sub

Private Sub datai2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dataf2.SetFocus
End If
End Sub

Private Sub Form_Activate()
datai.SetFocus
Adodc1.Refresh
End Sub

Private Sub lojasele_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    admcartao.SetFocus
End If
End Sub

Private Sub lojasele_LostFocus()
On Error GoTo eorkr
If Len(Trim(lojasele)) > 0 And Trim(lojasele) <> "TODAS" Then
               With Adodc2.Recordset
                     .MoveFirst
                     .Find ("nome='" & lojasele & "'")
                     If Not .EOF Then
                        codloja2 = !codigo
                     End If
                     
               End With
            Else
               lojasele = "TODAS"
               codloja2 = 999
            End If
            Exit Sub
eorkr:
            MsgBox Err.Description
            
End Sub
