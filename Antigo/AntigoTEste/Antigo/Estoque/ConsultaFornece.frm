VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ConsultaFornece 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Consulta de Fornecedores"
   ClientHeight    =   3390
   ClientLeft      =   4920
   ClientTop       =   5580
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   ScaleHeight     =   3390
   ScaleWidth      =   6855
   ShowInTaskbar   =   0   'False
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaFornece.frx":0000
      Height          =   2520
      Left            =   15
      TabIndex        =   4
      Top             =   450
      Width           =   6810
      _ExtentX        =   12012
      _ExtentY        =   4445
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
         DataField       =   "NOME"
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
      BeginProperty Column01 
         DataField       =   "CPF"
         Caption         =   "CNPJ/CPF"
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
            ColumnWidth     =   4275,213
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1785,26
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   390
      Left            =   15
      Top             =   2985
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   688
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
      RecordSource    =   "select * from fornecedores WHERE CODIGO=NULL order by nome"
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
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   2955
      TabIndex        =   3
      Top             =   3015
      Width           =   1950
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4620
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   45
      Width           =   1725
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Escolhe <Enter>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2895
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   45
      Width           =   1725
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "FORNECEDORES"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   375
      Left            =   75
      TabIndex        =   5
      Top             =   60
      Width           =   2520
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Procurar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   210
      Left            =   2190
      TabIndex        =   2
      Top             =   3045
      Width           =   1035
   End
End
Attribute VB_Name = "ConsultaFornece"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdAdd_Click()
 On Error GoTo AddErr
   With CadastroProdutos
        If .data2.Recordset.RecordCount > 0 Then
           With .data2.Recordset
                .MoveFirst
                .Find ("codigoforn=" & datPrimaryRs.Recordset!idunico)
                If Not .EOF Then
                   MsgBox "Fornecedor ja Selecionado!!!", vbInformation, "Selecionar Fornecedor"
                   Exit Sub
                End If
           End With
        End If
        
        .data2.Recordset.AddNew
        .data2.Recordset!codigo = .CHAVEUNICA
        .data2.Recordset!codigoforn = datPrimaryRs.Recordset!idunico
        .data2.Recordset.Update
        .data2.Recordset.MoveLast
        .data2.Refresh
       
   End With
 
  Exit Sub
AddErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_Click()
Unload Me
 End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

 

Private Sub datPrimaryRs_Reposition()
           ' datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
End Sub

 
Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 13 Then
               'cmdAdd_Click
            ElseIf KeyCode = 27 Then
                   cmdClose_Click
            End If
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    cmdAdd_Click
End If
End Sub




Private Sub Form_Activate()
           Text1.SetFocus
           datPrimaryRs.RecordSource = "SELECT * FROM FORNECEDORES WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
           datPrimaryRs.Refresh
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eroroei
            If KeyCode = 13 Then
                cmdAdd_Click
            End If
            If KeyCode > 32 And Len(Trim(Text1)) > 0 Then
                With datPrimaryRs.Recordset
                     If .RecordCount > 0 Then
                        .MoveFirst
                        .Find ("nome like '" & Text1 & "*'")
                     End If
                End With
            End If
            Exit Sub
eroroei:
            MsgBox Err.Description
            Resume Next
End Sub
