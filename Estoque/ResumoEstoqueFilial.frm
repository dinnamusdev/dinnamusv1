VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ResumoEstoqueFilial 
   Caption         =   "Estoque Por Filial"
   ClientHeight    =   3435
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6645
   LinkTopic       =   "Form2"
   ScaleHeight     =   3435
   ScaleWidth      =   6645
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      Height          =   435
      Left            =   4935
      TabIndex        =   2
      Top             =   2880
      Width           =   1560
   End
   Begin MSDataGridLib.DataGrid dbgEstoqueFilial 
      Height          =   2130
      Left            =   90
      TabIndex        =   1
      Top             =   720
      Width           =   6405
      _ExtentX        =   11298
      _ExtentY        =   3757
      _Version        =   393216
      BackColor       =   12648447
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "NomeFilial"
         Caption         =   "Filial"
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
         DataField       =   "Estoque"
         Caption         =   "Estoque"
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
            ColumnWidth     =   3960
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label txtProduto 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   75
      TabIndex        =   0
      Top             =   105
      Width           =   6420
   End
End
Attribute VB_Name = "ResumoEstoqueFilial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoProduto As Long


Private Sub Command1_Click()
    On Error Resume Next
    
    FechaConexaoUniversal True
    Unload Me
    
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskdjk
Dim rstTMp As New ADODB.Recordset
AbrirConexaoUniversal


rstTMp.Open "select Filial.NomeFilial,EstoqueFilial.Estoque from EstoqueFilial " & _
            "inner join filial on Filial.CodigoFilial=EstoqueFilial.CodigoFilial" & _
            " where EstoqueFilial.codigoproduto =" & nCodigoProduto, cnConexaoUniversal, adOpenDynamic, adLockOptimistic

Set dbgEstoqueFilial.DataSource = rstTMp

Exit Sub
skdjskdjk:
MsgBox Err.Description
 



End Sub

