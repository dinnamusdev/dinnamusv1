VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form ConsultaCaixa 
   BackColor       =   &H00000000&
   Caption         =   "Resumo do Caixa"
   ClientHeight    =   8385
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11580
   Icon            =   "ConsultaCaixa.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8385
   ScaleWidth      =   11580
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid GRADES 
      Bindings        =   "ConsultaCaixa.frx":1CFA
      Height          =   1680
      Left            =   6375
      TabIndex        =   9
      Top             =   2685
      Width           =   4830
      _ExtentX        =   8520
      _ExtentY        =   2963
      _Version        =   393216
      BackColor       =   15400445
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Codigo"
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
         DataField       =   "DESCRICAO"
         Caption         =   "Conta"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2099,906
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1200,189
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid GRADEE 
      Bindings        =   "ConsultaCaixa.frx":1D0F
      Height          =   1620
      Left            =   6375
      TabIndex        =   8
      Top             =   375
      Width           =   4830
      _ExtentX        =   8520
      _ExtentY        =   2858
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   15400445
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Codigo"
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
         DataField       =   "DESCRICAO"
         Caption         =   "Conta"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   2160
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   1184,882
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btEntrada 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "Nova &Entrada"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   280
      Left            =   9990
      MaskColor       =   &H00C0FFFF&
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   110
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Height          =   3015
      Left            =   6405
      TabIndex        =   18
      Top             =   4800
      Width           =   4830
      Begin VB.CommandButton btSFinal 
         BackColor       =   &H00C0C0C0&
         Caption         =   ">>"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   365
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Efetua a saída de caixa do saldo final."
         Top             =   2060
         Width           =   450
      End
      Begin VB.CommandButton btSaldo 
         BackColor       =   &H00C0C0C0&
         Caption         =   ">>"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   365
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   26
         ToolTipText     =   "Efetua a saída de caixa do saldo."
         Top             =   1190
         Width           =   450
      End
      Begin MSMask.MaskEdBox SaldoCaixa 
         Height          =   360
         Left            =   1560
         TabIndex        =   20
         Top             =   1170
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   635
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox SALDOFINAL 
         Height          =   360
         Left            =   1560
         TabIndex        =   21
         Top             =   2040
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   635
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Saldo de Caixa"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1567
         TabIndex        =   23
         Top             =   840
         Width           =   1710
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Saldo Final"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1785
         TabIndex        =   22
         Top             =   1680
         Width           =   1275
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "SALDOS FINAIS DO CAIXA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   0
         TabIndex        =   19
         Top             =   120
         Width           =   4785
      End
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Imprimir - F12"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8040
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   7920
      Width           =   1605
   End
   Begin MSComDlg.CommonDialog impressora 
      Left            =   7470
      Top             =   6750
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      PrinterDefault  =   0   'False
   End
   Begin MSMask.MaskEdBox TOTALE 
      Height          =   300
      Left            =   9855
      TabIndex        =   10
      Top             =   2040
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSDataGridLib.DataGrid gradevendedor 
      Bindings        =   "ConsultaCaixa.frx":1D26
      Height          =   2895
      Left            =   255
      TabIndex        =   4
      Top             =   4860
      Width           =   5970
      _ExtentX        =   10530
      _ExtentY        =   5106
      _Version        =   393216
      BackColor       =   15400445
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "CodigoVendedor"
         Caption         =   "Codigo"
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
         DataField       =   "Vendedor"
         Caption         =   "Vendedor"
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
         DataField       =   "ValorVendedor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   3165,166
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1379,906
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command3 
      Caption         =   "SANGRIA"
      Height          =   855
      Left            =   1605
      Picture         =   "ConsultaCaixa.frx":1D3D
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6495
      Visible         =   0   'False
      Width           =   1635
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Sair - ESC"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9750
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7920
      Width           =   1485
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaCaixa.frx":217F
      Height          =   3795
      Left            =   240
      TabIndex        =   0
      Top             =   375
      Width           =   5970
      _ExtentX        =   10530
      _ExtentY        =   6694
      _Version        =   393216
      BackColor       =   15400445
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Tipo"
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
         DataField       =   "abertura"
         Caption         =   "(+) Abertura  "
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "recebimento"
         Caption         =   "Faturamento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2775,118
         EndProperty
         BeginProperty Column01 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1184,882
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1319,811
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   330
      Left            =   1635
      Top             =   1575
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc plano 
      Height          =   330
      Left            =   1635
      Top             =   1245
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
      RecordSource    =   "select * from planodecontas where codigo=null"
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   345
      Left            =   1470
      Top             =   1470
      Visible         =   0   'False
      Width           =   2910
      _ExtentX        =   5133
      _ExtentY        =   609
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
      RecordSource    =   "select * from saldocaixa where codigo=null"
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
   Begin MSAdodcLib.Adodc consulta 
      Height          =   330
      Left            =   1275
      Top             =   2145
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc ENTRADAS 
      Height          =   330
      Left            =   3045
      Top             =   1800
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc SAIDAS 
      Height          =   330
      Left            =   2475
      Top             =   2145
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSMask.MaskEdBox TOTALS 
      Height          =   300
      Left            =   9900
      TabIndex        =   12
      Top             =   4365
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox refaz 
      Height          =   285
      Left            =   4320
      TabIndex        =   14
      Text            =   "S"
      Top             =   2100
      Width           =   150
   End
   Begin MSAdodcLib.Adodc DetalheFormas 
      Height          =   330
      Left            =   1125
      Top             =   2145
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
      RecordSource    =   "select * from pagtoorc where codigo=null"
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
   Begin MSMask.MaskEdBox totalgeral 
      Height          =   340
      Left            =   4210
      TabIndex        =   16
      Top             =   4170
      Width           =   1995
      _ExtentX        =   3519
      _ExtentY        =   609
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton btSaida 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "Nova &Saída"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   280
      Left            =   9990
      MaskColor       =   &H00C0FFFF&
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   2420
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   $"ConsultaCaixa.frx":2193
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   495
      Left            =   360
      TabIndex        =   28
      Top             =   7800
      Width           =   5775
   End
   Begin VB.Label Label12 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      Caption         =   "TOTAL GERAL   "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   2280
      TabIndex        =   17
      Top             =   4185
      Width           =   2040
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Saidas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   8250
      TabIndex        =   13
      Top             =   4410
      Width           =   1560
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Entradas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   8205
      TabIndex        =   11
      Top             =   2085
      Width           =   1560
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Saídas Diversas ( F8 )"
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
      Height          =   285
      Left            =   6375
      TabIndex        =   7
      Top             =   2400
      Width           =   3600
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Entradas Diversas ( F7 )"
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
      Height          =   285
      Left            =   6375
      TabIndex        =   6
      Top             =   90
      Width           =   3600
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Resumo por Vendedor ( F6 )"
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
      Height          =   290
      Left            =   255
      TabIndex        =   5
      Top             =   4630
      Width           =   5950
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Resumo da Movimentação do Dia ( F5 )"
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
      Height          =   280
      Left            =   255
      TabIndex        =   2
      Top             =   95
      Width           =   5950
   End
End
Attribute VB_Name = "ConsultaCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Cod_Controle_Caixa As String

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyF5 Then
        DataGrid1.SetFocus
    ElseIf KeyCode = vbKeyF6 Then
        gradevendedor.SetFocus
    ElseIf KeyCode = vbKeyF7 Then
        GRADEE.SetFocus
    ElseIf KeyCode = vbKeyF8 Then
        GRADES.SetFocus
    ElseIf KeyCode = vbKeyF11 Then
        gradevendedor_DblClick
    ElseIf KeyCode = vbKeyF12 Then
        Command4_Click
    ElseIf KeyCode = vbKeyEscape Then
        Command2_Click
    End If


Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Private Sub MontatotaisPorVendedor()
   On Error GoTo dskdjskjd
    consulta.RecordSource = "SELECT CodigoVendedor, Vendedor, SUM(ValorVendedor) AS ValorVendedor FROM FINAL_TOTAL_VENDEDOR WHERE ControleCx='" & Cod_Controle_Caixa & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " GROUP BY CodigoVendedor, Vendedor ORDER BY SUM(ValorVendedor) DESC"
    consulta.Refresh
    nTotalEntradas = 0
    ENTRADAS.RecordSource = "SELECT CODIGO,DESCRICAO,VALOR FROM CAIXA WHERE ControleCx='" & Cod_Controle_Caixa & "' AND INICIO='P' AND CONTA not LIKE '1.%'  AND TIPO='Entrada' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
    ENTRADAS.Refresh
    With ENTRADAS.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                   nTotalEntradas = nTotalEntradas + !valor
                   .MoveNext
            Wend
            
         End If
    End With
    TOTALE = nTotalEntradas
    
    nTotalSaidas = 0
    SAIDAS.RecordSource = "SELECT CODIGO,DESCRICAO,VALOR FROM CAIXA WHERE ControleCx='" & Cod_Controle_Caixa & "' AND INICIO='P' AND CONTA not LIKE '1.%'  AND TIPO='Saída' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
    SAIDAS.Refresh
    With SAIDAS.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                   nTotalSaidas = nTotalSaidas + !valor
                   .MoveNext
            Wend
            
         End If
    End With
    TOTALS = nTotalSaidas
    SALDOFINAL = CCur(SALDOFINAL) + nTotalEntradas - nTotalSaidas
    SaldoCaixa = CCur(SaldoCaixa) + nTotalEntradas - nTotalSaidas
    

Exit Sub
dskdjskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub ImprimirResumoDeCaixa(cTipoImpressora As String)
On Error GoTo dkfjdkfj

If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
        
         Dim vPortaImpressora As String
         Dim ArvImpresso1, ArvImpresso2 As String
         vPortaImpressora = GetImpressoraCaixa()
         If Len(Trim(vPortaImpressora)) > 0 And (Left(Trim(vPortaImpressora), 3) = "LPT") And cTipoImpressora = "1" Then
            Open Trim(vPortaImpressora) For Output As #1
         Else
            Open "DinArquivImpresso.dai" For Output As #1
            ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
         End If
         
         If cTipoImpressora = "1" Then
            impressora.ShowPrinter
         End If
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
        
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
          
         Print #1, cNomeEmpresaAtiva
         Print #1, "-----------------------------------------------"
         Print #1, "RESUMO DO CAIXA DIA : " & date
         Print #1, "-----------------------------------------------"
         nAberturaAvista = 0
         With abrir.Recordset
              .MoveFirst
              .Find ("CONTA='1.1'")
              If Not .EOF Then
                  nAberturaAvista = !abertura
              End If
         End With
         Print #1, "ABERTURA DO CAIXA   R$ " & Format(nAberturaAvista, "##,###0.00")
         Print #1, "-----------------------------------------------"
         Print #1, "FATURAMENTO DE VENDA"
         Print #1, "-----------------------------------------------"
         nTotalFormas = 0
         With abrir.Recordset
              .MoveFirst
              While Not .EOF
                     cDescricao = Trim(Left(Trim(!descricao), 22))
                     If Len(cDecricao) < 22 Then
                        cDescricao = cDescricao & Space(22 - Len(cDescricao))
                     End If
                     If Not IsNull(!conta) Then
                       nTotalFormas = nTotalFormas + !Recebimento
                     End If
                     Print #1, Padr(IIf(IsNull(!conta), " ", Trim(!conta)), 3, " ") & "  " & cDescricao & Padl(IIf(IsNull(!Recebimento), 0, Format(!Recebimento, "###,##0.00")), 15)
                     .MoveNext
              Wend
              Print #1, "-----------------------------------------------"
              Print #1, "TOTAL GERAL" & Space(18) & Padl(IIf(IsNull(nTotalFormas), 0, Format(nTotalFormas, "###,##0.00")), 15)
              Print #1, "-----------------------------------------------"
         End With
         Print #1, " "
         Print #1, " "
         Print #1, "-----------------------------------------------"
         Print #1, "(+)REFORÇO DE CAIXA  **************************"
         Print #1, " "
         With ENTRADAS.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          cDescricao = Trim(Left(Trim(!descricao), 22))
                          If Len(cDecricao) < 22 Then
                             cDescricao = cDescricao & Space(22 - Len(cDescricao))
                          End If
                          Print #1, Padr(IIf(IsNull(!Codigo), " ", !Codigo), 3, " ") & "  " & cDescricao & Padl(IIf(IsNull(!valor), 0, Format(!valor, "###,##0.00")), 15)
                          .MoveNext
                Wend
                Print #1, "-----------------------------------------------"
                Print #1, "TOT.ENTRADAS" & Space(17) & Padl(IIf(IsNull(TOTALE), 0, Format(TOTALE, "###,##0.00")), 15)
                Print #1, "-----------------------------------------------"
             End If
         End With
         Print #1, " "
         Print #1, " "
         Print #1, "-----------------------------------------------"
         Print #1, "(-)SAIDAS DE CAIXA  **************************"
         Print #1, " "
         With SAIDAS.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          cDescricao = Trim(Left(Trim(!descricao), 22))
                          If Len(cDecricao) < 22 Then
                             cDescricao = cDescricao & Space(22 - Len(cDescricao))
                          End If
                          Print #1, Padr(IIf(IsNull(!Codigo), " ", !Codigo), 3, " ") & "  " & cDescricao & Padl(IIf(IsNull(!valor), 0, Format(!valor, "###,##0.00")), 15)
                          .MoveNext
                Wend
                Print #1, "-----------------------------------------------"
                Print #1, "TOT.SAIDAS  " & Space(17) & Padl(IIf(IsNull(TOTALS), 0, Format(TOTALS, "###,##0.00")), 15)
                Print #1, "-----------------------------------------------"
             End If
         End With
         Print #1, " "
         Print #1, "FATURAMENTO=(DINH.)+(REFORCO)-(SAIDA)"
         Print #1, " "
         Print #1, "R$ " & Format(Trim(SaldoCaixa), "###,##0.00")
         Print #1, " "
         Print #1, "SALDO.FINAL=(DINH.)+(REFORCO)-(SAIDA)+(FUNDO)"
         Print #1, " "
         Print #1, "R$ " & Format(Trim(SALDOFINAL), "###,##0.00")
         Print #1, "-----------------------------------------------"
         Print #1, "RESUMO POR VENDEDOR                            "
         Print #1, "-----------------------------------------------"
         With consulta.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                          cDescricao = Trim(Left(Trim(!Vendedor), 22))
                          If Len(cDecricao) < 22 Then
                             cDescricao = cDescricao & Space(22 - Len(cDescricao))
                          End If
                          Print #1, Padr(IIf(IsNull(!CodigoVendedor), " ", !CodigoVendedor), 3, " ") & "  " & cDescricao & Padl(IIf(IsNull(!ValorVendedor), 0, Format(!ValorVendedor, "###,##0.00")), 14)
                          .MoveNext
                           
                 Wend
              End If
              Print #1, "-----------------------------------------------"
         End With
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         'Printer.EndDoc

   Close #1
   If Len(ArvImpresso1) > 0 Then
          Open ArvImpresso1 For Input As #1
               ArvImpresso2 = Input(LOF(1), #1)
          Close
          If cTipoImpressora = "1" Then
                Printer.Print " "
                Printer.Print " "
                Printer.Print ArvImpresso2
                Printer.EndDoc
          Else
               If Not ImprimirRelatorioGerencial(ArvImpresso2) Then
                   MsgBox "Não foi possível imprimir o relatório gerencial", vbInformation
               End If
          End If
    End If
   
   
End If

Exit Sub
dkfjdkfj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btEntrada_Click()
caixa.Show 1
End Sub

Private Sub btSaida_Click()
caixa.Show 1
End Sub

Private Sub btSaldo_Click()
caixa.vValorMovimentacao = Trim(SaldoCaixa.Text)
caixa.Show 1
End Sub

Private Sub btSFinal_Click()
caixa.vValorMovimentacao = Trim(SALDOFINAL.Text)
caixa.Show 1
End Sub

Private Sub btSaldo_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Form_Activate()
On Error GoTo sssssss
If cCodCaixa = "" Then
   MsgBox "Caixa não foi aberto pelo Operador", vbInformation, "Consulta de Caixa"
   Unload Me
   Exit Sub
Else
    '***************NOVO CODIGO PARA VERIFICAR A SE O OPERADOR DE CAIXA POSSUI UM CAIXA ABERTO
    
    datPrimaryRs.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND OperadorCX=" & CodOperadorCaixa & " and loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")"
    datPrimaryRs.Refresh
    
    If datPrimaryRs.Recordset.RecordCount = 0 Then
        MsgBox "Você não possui nenhum caixa aberto em seu nome.", vbInformation, "Consulta de Caixa"
        Unload Me
        Exit Sub
    End If
       
    If IIf(IsNull(datPrimaryRs.Recordset.Fields("caixaoff").Value), False, datPrimaryRs.Recordset.Fields("caixaoff").Value) Then
       MsgBox "O Caixa selecionado é um CAIXA OFFLINE. ACESSO SOMENTE NO PDV", vbExclamation
       Unload Me
       Exit Sub
    End If

    
    Cod_Controle_Caixa = datPrimaryRs.Recordset!controlecx
    datPrimaryRs.RecordSource = "select * from caixa where codigo=null"
    datPrimaryRs.Refresh
End If



Me.Caption = "Resumo do Caixa: " & cCodCaixa & " - Operador: " & Form1.lbNomeUsuario
 
SALDOFINAL = 0
SaldoCaixa = 0
TOTALS = 0
TOTALE = 0



        abrir.RecordSource = "select * from saldocaixa  where controleCx='CONSULTA_GERAL'"
        abrir.Refresh
            With abrir.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                    End If
                     While Not .EOF
                           .Delete
                           .MoveNext
                     Wend
            End With
        Plano.Refresh

           With Plano.Recordset
                Plano.RecordSource = "select * from planodecontas where conta like '1%' and origem = 'A' and loja=" & RetornaCodigoLojaMatriz
                Plano.Refresh
                If Plano.Recordset.RecordCount > 0 Then
                   Plano.Recordset.MoveFirst
                   nTotalGeral = 0
                   While Not Plano.Recordset.EOF
                             ConsultaCaixa.Refresh
                             abrir.Recordset.AddNew
                             abrir.Recordset!Codigo = GerarNovoCodigoTabela(abrir.ConnectionString, "saldocaixa")
                             abrir.Recordset!Data = MaskEdBox1
                             abrir.Recordset!conta = Plano.Recordset!conta
                             abrir.Recordset!CODCAIXA = CodOperadorCaixa
                             abrir.Recordset!ObjetoCaixa = cCodCaixa
                             abrir.Recordset!descricao = Plano.Recordset!descricao
                             abrir.Recordset!controlecx = "CONSULTA_GERAL"

                             
                             datPrimaryRs.RecordSource = "select sum(valor) as TotalAbertura from caixa where conta='" & Plano.Recordset!conta & "' and tipo='Entrada' and inicio='S' and ControleCx='" & Cod_Controle_Caixa & "'"
                             datPrimaryRs.Refresh
                             nTotalAbertura = IIf(IsNull(datPrimaryRs.Recordset!totalabertura), 0, datPrimaryRs.Recordset!totalabertura)
                             
                             nTotalSangria = 0
                             nTotalReforco = 0
                             
                             datPrimaryRs.RecordSource = "select sum(pagtoorc.valor) as TotalRecebimento from Pagtoorc inner join dadosorc on dadosorc.codigo=pagtoorc.codigo where pagtoorc.forma='" & Plano.Recordset!conta & "' and isnull(pagtoorc.ControleCx,dadosorc.controlecx)='" & Cod_Controle_Caixa & "' and dadosorc.recebido<>'G'"
                             datPrimaryRs.Refresh
                             nTotalRecebimento = IIf(IsNull(datPrimaryRs.Recordset!TotalRecebimento), 0, datPrimaryRs.Recordset!TotalRecebimento)
                             
                             datPrimaryRs.RecordSource = "select sum(valor) as TotalRecebimento from PagtoServico where forma='" & Plano.Recordset!conta & "' and ControleCx='" & Cod_Controle_Caixa & "'"
                             datPrimaryRs.Refresh
                             nTotalRecebimentoOS = IIf(IsNull(datPrimaryRs.Recordset!TotalRecebimento), 0, datPrimaryRs.Recordset!TotalRecebimento)
                             
                             
                             datPrimaryRs.RecordSource = "select sum(valor) as TotalSaidaCx from caixa where conta='" & Plano.Recordset!conta & "' and tipo='Saída' AND INICIO = 'P' and ControleCx='" & Cod_Controle_Caixa & "'"
                             datPrimaryRs.Refresh
                             nTotalSaidaCX = IIf(IsNull(datPrimaryRs.Recordset!TotalSaidaCx), 0, datPrimaryRs.Recordset!TotalSaidaCx)
                             
                             ''datPrimaryrs.RecordSource = "select sum(valor) as TotalEntCC from caixa where contrapartida='" & plano.Recordset!conta & "' and tipo='Saída' AND INICIO = 'P' and ControleCx='" & Cod_Controle_Caixa & "'"
                             '' datPrimaryrs.Refresh
                             nTotalSCCCX = 0 'IIf(IsNull(datPrimaryrs.Recordset!TotalEntCC), 0, datPrimaryrs.Recordset!TotalEntCC)
                             
                             '' datPrimaryrs.RecordSource = "select sum(valor) as TotalSaiCC from caixa where contrapartida='" & plano.Recordset!conta & "' and tipo='Entrada' and ControleCx='" & Cod_Controle_Caixa & "'"
                             '' datPrimaryrs.Refresh
                             nTotalECCCX = 0 ' IIf(IsNull(datPrimaryrs.Recordset!TotalsaiCC), 0, datPrimaryrs.Recordset!TotalsaiCC)
                             
                             If Trim(Plano.Recordset!conta) = "1.1" Then
                                SaldoCaixa = nTotalRecebimento + nTotalRecebimentoOS
                                SALDOFINAL = nTotalRecebimento + nTotalAbertura + nTotalRecebimentoOS
                             End If
                             
                           
                             abrir.Recordset!abertura = nTotalAbertura
                             abrir.Recordset!sangria = nTotalSangria
                             abrir.Recordset!reforco = nTotalReforco
                             abrir.Recordset!pagamento = nTotalSaidaCX + nTotalSCCCX
                             nSaldoConta = (nTotalRecebimento - nTotalSaidaCX) + (nTotalECCCX - nTotalSCCCX)
                             abrir.Recordset!Recebimento = nTotalRecebimento - nTotalECCCX + nTotalRecebimentoOS
                             nTotalGeral = nTotalGeral + abrir.Recordset!Recebimento
                             abrir.Recordset!fechamento = (nTotalAbertura + nTotalReforco + nSaldoConta) - nTotalSangria
                             abrir.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                             abrir.Recordset.Update
                             ret = MontaPorFormasDePagamento(Plano.Recordset!conta, CInt(CodOperadorCaixa), CInt(cCodCaixa), Cod_Controle_Caixa)
                             Plano.Recordset.MoveNext
                   Wend
                   totalgeral = nTotalGeral
                   datPrimaryRs.RecordSource = "select * from caixa where codigo=null"
                   datPrimaryRs.Refresh
                   abrir.Recordset.MoveFirst
                End If
           End With
       MontatotaisPorVendedor
Exit Sub
sssssss:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Form_Load()
nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
MaskEdBox1 = Format(date, "dd/mm/yy")
End Sub

Private Sub GRADEE_dblClick()
On Error GoTo sdkjsjdk

If ENTRADAS.Recordset.AbsolutePosition > 0 Then
   caixa.opcao = ENTRADAS.Recordset!Codigo
   caixa.Show 1
End If

Exit Sub
sdkjsjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub GRADEE_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub GRADES_DblClick()
On Error GoTo sdkjsjdk

If SAIDAS.Recordset.AbsolutePosition > 0 Then
   caixa.opcao = SAIDAS.Recordset!Codigo
   caixa.Show 1
End If

Exit Sub
sdkjsjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub GRADES_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub gradevendedor_DblClick()

On Error GoTo dkfjdkfj

If consulta.Recordset.AbsolutePosition > 0 Then
   ConsultaOrcVendedor.opcao = consulta.Recordset!CodigoVendedor
   ConsultaOrcVendedor.vNomeVendedor = consulta.Recordset!Vendedor
   ConsultaOrcVendedor.Cod_Controle_Caixa = Cod_Controle_Caixa
   ConsultaOrcVendedor.Show 1
End If

Exit Sub
dkfjdkfj:
MsgBox Err.Description
Resume Next


End Sub



Function MontaPorFormasDePagamento(cConta As String, nCodCaixa As Integer, nObjetoCaixa As Integer, CodControleCX As String)
On Error GoTo dkfjdjkfdj
DetalheFormas.RecordSource = "SELECT pagtoorc.grupoforma, SUM(pagtoorc.valor) AS valorforma FROM pagtoorc INNER JOIN dadosorc ON dadosorc.codigo = pagtoorc.codigo " & _
                             "WHERE (dadosorc.recebido = 'S' OR dadosorc.recebido = 'R') AND pagtoorc.forma = '" & cConta & "' AND isnull(pagtoorc.ControleCx,dadosorc.controlecx) = '" & CodControleCX & "' GROUP BY pagtoorc.grupoforma" & _
                             " union " & _
                             "SELECT pagtoServico.grupoforma+ '-(OS)', SUM(pagtoServico.valor) AS valorforma " & _
                             "FROM pagtoServico INNER JOIN Atendimento " & _
                             "ON Atendimento.codigo = pagtoServico.codigo " & _
                             "WHERE pagtoServico.forma = '" & cConta & "' " & _
                             "AND pagtoServico.ControleCx = '" & CodControleCX & "' " & _
                             "GROUP BY pagtoServico.grupoforma+'-(OS)'"
DetalheFormas.Refresh
With DetalheFormas.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  abrir.Recordset.AddNew
                  abrir.Recordset!Codigo = GerarNovoCodigoTabela(abrir.ConnectionString, "saldocaixa")
                  abrir.Recordset!Data = date
                  abrir.Recordset!descricao = "   " & LCase(!GRUPOFORMA)
                  abrir.Recordset!ObjetoCaixa = nObjetoCaixa
                  abrir.Recordset!CODCAIXA = nCodCaixa
                  abrir.Recordset!Recebimento = !ValorForma
                  abrir.Recordset!controlecx = "CONSULTA_GERAL"
                  abrir.Recordset.Update
                  .MoveNext
        Wend
     End If
End With
Exit Function
dkfjdjkfdj:
MsgBox Err.Description
Resume Next
End Function

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If
End Sub

Private Sub Command1_Click()
If Not IsDate(MaskEdBox1) Then
   MsgBox "Informe um data valida !!!!", vbInformation, "Resumo de Caixa"
Else
   Form_Activate
End If
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()
sangriacaixa.Show 1
End Sub

Private Sub Command4_Click()
On Error GoTo skdjsk

Dim cRet As String

cRet = InputBox("Informe o tipo de impressora (1-NORMAL)(2-FISCAL) :", "Impressão do Fechamento de Caixa", "1")
If cRet = "1" Or cRet = "2" Then
    ImprimirResumoDeCaixa cRet
Else
    MsgBox "Não foi informado um valor válido", vbInformation
End If

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                SendKeys "{down}"
            End If
End Sub

Private Sub gradevendedor_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub SaldoCaixa_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
KeyCode = 0
End Sub

Private Sub SALDOFINAL_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
KeyCode = 0
End Sub

Private Sub TOTALE_GotFocus()
GRADEE.SetFocus
End Sub

Private Sub TOTALE_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
KeyCode = 0
End Sub

Private Sub totalgeral_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
KeyCode = 0
End Sub

Private Sub TOTALS_GotFocus()
GRADES.SetFocus
End Sub

Private Sub TOTALS_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
KeyCode = 0
End Sub
