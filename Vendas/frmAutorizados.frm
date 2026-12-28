VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmAutorizados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Autorizados a Comprar"
   ClientHeight    =   3540
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6900
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
   ScaleWidth      =   6900
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&FECHAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   4875
      TabIndex        =   2
      Top             =   2955
      Width           =   1905
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&SELECIONAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   180
      TabIndex        =   1
      Top             =   2970
      Width           =   1905
   End
   Begin MSDataGridLib.DataGrid dbgAutorizados 
      Height          =   2670
      Left            =   135
      TabIndex        =   0
      Top             =   165
      Width           =   6660
      _ExtentX        =   11748
      _ExtentY        =   4710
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
         DataField       =   "CPF"
         Caption         =   "CPF/CNPJ"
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
         DataField       =   "NOME"
         Caption         =   "NOME"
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
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4440,189
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmAutorizados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vForm As String
Public dDaoAutorizados As New DAO_DinnamuS.conexao
Public nCodigoCliente As Double
Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
On Error GoTo skdjskjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgAutorizados.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
       If vForm = "Orçamento" Then
       
          ChequesOrc.Clientes_CodigoTitular = CDbl(.Fields("codigo").Value)
          ChequesOrc.Clientes_CPFTitular = IIf(IsNull(.Fields("cpf").Value), "", .Fields("cpf").Value)
          ChequesOrc.Clientes_NomeTitular = .Fields("nome").Value
       ElseIf vForm = "Unificacao" Then
          frmNovaUnificacao.Clientes_CodigoTitular = CDbl(.Fields("codigo").Value)
          frmNovaUnificacao.Clientes_CPFTitular = IIf(IsNull(.Fields("cpf").Value), "", .Fields("cpf").Value)
          frmNovaUnificacao.Clientes_NomeTitular = .Fields("nome").Value
       End If
       
       
       
     End If
End With

Unload Me

Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub dbgAutorizados_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdOK.SetFocus
End If
End Sub

Private Sub Form_Activate()
On Error GoTo dskdjk

Set dbgAutorizados.DataSource = dDaoAutorizados.GerarResultSet("select * from clientes where codigoclienteresp in (select idunico from clientes where codigo=" & nCodigoCliente & ") or codigo=" & nCodigoCliente & " order by codigo")
dbgAutorizados.Refresh
dbgAutorizados.SetFocus


Exit Sub
dskdjk:
MsgBox Err.Description
End Sub


