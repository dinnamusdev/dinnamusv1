VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmListarCaixasAberto 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Caixas Abertos"
   ClientHeight    =   3450
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6795
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3450
   ScaleWidth      =   6795
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Caixas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3225
      Left            =   90
      TabIndex        =   0
      Top             =   150
      Width           =   6645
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
         Height          =   450
         Left            =   3150
         TabIndex        =   3
         Top             =   2715
         Width           =   1725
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
         Height          =   450
         Left            =   4875
         TabIndex        =   2
         Top             =   2715
         Width           =   1725
      End
      Begin MSDataGridLib.DataGrid dbgCaixas 
         Height          =   2400
         Left            =   90
         TabIndex        =   1
         Top             =   285
         Width           =   6510
         _ExtentX        =   11483
         _ExtentY        =   4233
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
         ColumnCount     =   3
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
         BeginProperty Column02 
            DataField       =   "NomeOperador"
            Caption         =   "Operador"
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
            MarqueeStyle    =   3
            AllowRowSizing  =   -1  'True
            AllowSizing     =   -1  'True
            BeginProperty Column00 
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2445,166
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   2385,071
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmListarCaixasAberto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoLoja As Integer
Public nCaixaSelecionado As Integer

Private Sub cmdFechar_Click()
nCaixaSelecionado = 0
Unload Me
End Sub

Private Sub cmdSelecionar_Click()
On Error GoTo msdksjdj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCaixas.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        nCaixaSelecionado = !codigo
        Me.Hide
     End If
End With


Exit Sub
msdksjdj:
MsgBox Err.Description

End Sub

Private Sub dbgCaixas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdSelecionar_Click
ElseIf KeyAscii = 27 Then
    KeyAscii = 0
    cmdFechar_Click
End If
    
End Sub

Private Sub Form_Activate()
On Error GoTo SKJSDJK


Set dbgCaixas.DataSource = Checkout_CarregarDadosCaixa(nCodigoLoja)

dbgCaixas.SetFocus


Exit Sub
SKJSDJK:
MsgBox Err.Description
End Sub

