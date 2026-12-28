VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmSincronizarConfigurar 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7920
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7020
   LinkTopic       =   "Form1"
   ScaleHeight     =   7920
   ScaleWidth      =   7020
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtLocalizarArquivo 
      BackColor       =   &H00FFFFFF&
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
      Height          =   375
      Left            =   2760
      TabIndex        =   8
      Top             =   600
      Width           =   4080
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0C0&
      Height          =   75
      Left            =   45
      TabIndex        =   5
      Top             =   6630
      Width           =   6945
   End
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "&Confirmar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   2535
      Picture         =   "frmSincronizarConfigurar.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6825
      Width           =   1770
   End
   Begin MSDataGridLib.DataGrid dbgArquivos 
      Height          =   5040
      Left            =   60
      TabIndex        =   3
      Top             =   1110
      Width           =   6840
      _ExtentX        =   12065
      _ExtentY        =   8890
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   21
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
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "nomearquivo"
         Caption         =   "Arquivo"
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
         DataField       =   "status"
         Caption         =   "Sincronizar ?"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   "0,000E+00"
            HaveTrueFalseNull=   1
            TrueValue       =   ">> SIM <<"
            FalseValue      =   "<< NÃO >>"
            NullValue       =   "<< NÃO >>"
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         AllowRowSizing  =   -1  'True
         AllowSizing     =   -1  'True
         BeginProperty Column00 
            ColumnWidth     =   4814,929
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   1454,74
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdFechar 
      BackColor       =   &H00000000&
      Height          =   375
      Left            =   6585
      MaskColor       =   &H00000000&
      Picture         =   "frmSincronizarConfigurar.frx":1082
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      UseMaskColor    =   -1  'True
      Width           =   420
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LOCALIZAR ARQUIVO"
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
      Height          =   360
      Left            =   75
      TabIndex        =   7
      Top             =   615
      Width           =   2685
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TECLA <ESPAÇO> - MUDA CAMPO SINCRONIZAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   90
      TabIndex        =   6
      Top             =   6240
      Width           =   6810
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   7500
      Left            =   0
      TabIndex        =   2
      Top             =   375
      Width           =   7005
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DINNAMUS UPDATE - ARQUIVOS DA INSTALAÇÃO"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   7035
   End
End
Attribute VB_Name = "frmSincronizarConfigurar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormaActive As Boolean
Function IniciarUI() As Boolean
On Error GoTo sdkjskj

Conexao.BeginTrans

Dim rstTmp As New ADODB.Recordset

rstTmp.Open "select id,nomearquivo,status from dinnamus_arquivos order by nomearquivo", Conexao, adOpenStatic, adLockOptimistic

Set dbgArquivos.DataSource = rstTmp
IniciarUI = True

Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Private Sub cmdConfirmar_Click()
On Error GoTo kcjskjds

If MsgBox("CONFIRMA AS MODIFICAÇÕES NO SISTEMA DE ATUALIZAÇÃO ?", vbQuestion + vbYesNo) = vbYes Then
     
        Conexao.CommitTrans
        MsgBox "SISTEMA DE ATUALIZAÇÃO MODIFICADO COM SUCESSO. NÃO PROXIMA ATUALIZAÇÃO AS MUDANÇAS TERAM EFEITO", vbInformation
        Unload Me
     
End If

Exit Sub
kcjskjds:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Conexao.RollbackTrans
Unload Me
End Sub

Private Sub dbgArquivos_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjsk

If KeyAscii = 32 Then
    Dim rstTmp As New ADODB.Recordset
    
    Set rstTmp = dbgArquivos.DataSource
    
    If rstTmp.AbsolutePosition > 0 Then
       rstTmp.Fields("status").Value = Not rstTmp.Fields("status").Value
       rstTmp.UpdateBatch adAffectAllChapters
    End If

End If
Exit Sub
sdkjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
If Not bFormaActive Then
    bFormaActive = True
    If Not IniciarUI Then Unload Me
End If
End Sub

Private Sub txtLocalizarArquivo_Change()
On Error GoTo sdkjsk

If Len(Trim(txtLocalizarArquivo)) > 0 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dbgArquivos.DataSource
   If rstTmp.RecordCount > 0 Then
      rstTmp.MoveFirst
      rstTmp.Find "nomearquivo like '" & txtLocalizarArquivo & "*'"
      If rstTmp.EOF Then
         MsgBox "ARQUIVO NÃO LOCALIZADA", vbExclamation
      End If
      
      
   End If
End If


Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub

Private Sub txtLocalizarArquivo_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown Then
    dbgArquivos.SetFocus
End If
End Sub
