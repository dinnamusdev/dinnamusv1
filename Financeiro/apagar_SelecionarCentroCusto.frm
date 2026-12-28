VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form apagar_SelecionarCentroCusto 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Centro De Custo"
   ClientHeight    =   4875
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7245
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4875
   ScaleWidth      =   7245
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Height          =   1035
      Left            =   60
      TabIndex        =   2
      Top             =   3720
      Width           =   7170
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar"
         Height          =   765
         Left            =   5685
         Picture         =   "apagar_SelecionarCentroCusto.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Selecionar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   240
         Picture         =   "apagar_SelecionarCentroCusto.frx":0C02
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   180
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Lista de C. de Custo Disponíveis"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3660
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   7185
      Begin MSDataGridLib.DataGrid dbgCentroCusto 
         Height          =   3075
         Left            =   195
         TabIndex        =   1
         Top             =   390
         Width           =   6840
         _ExtentX        =   12065
         _ExtentY        =   5424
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
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "Codigo"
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
            DataField       =   "Nome"
            Caption         =   "Nome"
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
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4619,906
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "apagar_SelecionarCentroCusto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cNomeCentroDeCusto As String
Public nCodigoCentroCustoSelecionado As Integer


Private Sub cmdAdd_Click()
On Error GoTo dskdkjsk

Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgCentroCusto.DataSource

If rstTmp.AbsolutePosition > 0 Then
   nCodigoCentroCustoSelecionado = rstTmp!codigo
   cNomeCentroDeCusto = rstTmp!nome
   Me.Hide
End If



Exit Sub
dskdkjsk:
MsgBox Err.Description

End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub



Private Sub dbgCentroCusto_DblClick()
cmdAdd_Click
End Sub

Private Sub dbgCentroCusto_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
   cmdAdd_Click
End If

End Sub

Private Sub Form_Activate()
On Error GoTo ssdskj

Set dbgCentroCusto.DataSource = CentroCusto_Consultar(Form1.lojaAtual.Recordset!codigo)




Exit Sub
ssdskj:
MsgBox Err.Description


End Sub


Private Sub Form_Load()
On Error GoTo ssdskj

CentroCusto_IniciarDao

Exit Sub
ssdskj:
MsgBox Err.Description
End Sub


   
Private Sub Form_Unload(Cancel As Integer)
nCodigoCentroCustoSelecionado = 0
End Sub
