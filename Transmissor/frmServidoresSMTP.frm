VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmServidoresSMTP 
   BackColor       =   &H00808080&
   BorderStyle     =   0  'None
   ClientHeight    =   5550
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8280
   LinkTopic       =   "Form1"
   ScaleHeight     =   5550
   ScaleWidth      =   8280
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "SERVIDORES SMTP CADASTRADOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5265
      Left            =   90
      TabIndex        =   0
      Top             =   75
      Width           =   8085
      Begin VB.CommandButton cmdSelecionar 
         Caption         =   "&Selecionar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   270
         TabIndex        =   4
         Top             =   405
         Width           =   1125
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   6480
         TabIndex        =   3
         Top             =   435
         Width           =   1125
      End
      Begin MSDataGridLib.DataGrid dbgServidoresSMTP 
         Height          =   4050
         Left            =   120
         TabIndex        =   1
         Top             =   1035
         Width           =   7770
         _ExtentX        =   13705
         _ExtentY        =   7144
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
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
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "DescricaoServidor"
            Caption         =   "Servidor"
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
            DataField       =   "servidor"
            Caption         =   "Servidor"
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
            DataField       =   "porta"
            Caption         =   "Porta"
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
            DataField       =   "ssl"
            Caption         =   "SSL"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "SIM"
               FalseValue      =   "NÃO"
               NullValue       =   "NÃO"
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "autenticaR"
            Caption         =   "Autenticar"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "SIM"
               FalseValue      =   "NÃO"
               NullValue       =   "NÃO"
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
               ColumnWidth     =   2984,882
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   945,071
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   734,74
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   975,118
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   675
         Left            =   120
         TabIndex        =   2
         Top             =   300
         Width           =   7755
      End
   End
End
Attribute VB_Name = "frmServidoresSMTP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdSelecionar_Click()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgServidoresSMTP.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        frmConfig.txtServidorSMTP = .Fields("servidor").Value
        frmConfig.txtPortaSMTP = .Fields("porta").Value
        frmConfig.chkSSLSMTP.Value = IIf(.Fields("ssl").Value, 1, 0)
        frmConfig.chkAutenticarSMTP.Value = IIf(.Fields("autenticar").Value, 1, 0)
        Unload Me
     End If
End With


Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
On Error GoTo skdjskj


Set dbgServidoresSMTP.DataSource = getDao.GerarResultSet("select * FROM Transmissor_ServidoresSMTP")

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

