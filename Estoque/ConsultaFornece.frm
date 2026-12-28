VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaFornece 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Fornecedores"
   ClientHeight    =   3720
   ClientLeft      =   4965
   ClientTop       =   5910
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3720
   ScaleWidth      =   6855
   ShowInTaskbar   =   0   'False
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
      Height          =   300
      Left            =   2805
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   90
      Width           =   1725
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaFornece.frx":0000
      Height          =   2520
      Left            =   45
      TabIndex        =   3
      Top             =   450
      Width           =   6810
      _ExtentX        =   12012
      _ExtentY        =   4445
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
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
      Left            =   525
      Top             =   2505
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
      Left            =   840
      TabIndex        =   2
      Top             =   105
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
      Left            =   5010
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3165
      Width           =   1725
   End
   Begin VB.Label Label17 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   570
      Left            =   30
      TabIndex        =   4
      Top             =   3045
      Width           =   6795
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
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   75
      TabIndex        =   1
      Top             =   135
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
        
        If .AcessarExternamenteDaoDinnamus().GerarResultSet("select 1 from forneceproduto where codigo=" & .CHAVEUNICA).RecordCount > 0 Then
           MsgBox "O cadastros de produto permite Apenas um fornecedor", vbInformation, Me.Caption
           Exit Sub
        End If
        
        If .AcessarExternamenteDaoDinnamus().GerarResultSet("select 1 from forneceproduto where codigoforn=" & datPrimaryRs.Recordset!idunico & " and codigo=" & .CHAVEUNICA).RecordCount > 0 Then
           MsgBox "O fornecedor já foi incluido na ficha do produto", vbInformation, Me.Caption
           Exit Sub
        End If
        .AcessarExternamenteDaoDinnamus().ExecutaSQL "insert into forneceproduto (codigo,codigoforn) values (" & .CHAVEUNICA & "," & datPrimaryRs.Recordset!idunico & ") "
        If Not .AcessarExternamenteDaoDinnamus().ErrosTransacao Then
           Sincronismo_AtualizarUltimaModificacao_Produto CadastroProdutos.dtprod1.Recordset.Fields("chaveunica").Value, Form1.lojaAtual.Recordset!codigo, CadastroProdutos.ddaoDinnamus
           MsgBox "Fornecedor incluido na ficha do produto com sucesso!!!!", vbInformation, Me.Caption
        Else
           MsgBox "Não foi possível incluir o fornecedor na ficha do produto !!!" & vbcrfl & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
        End If
       
   End With
 
  Exit Sub
AddErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = 27 Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_Click()
Unload Me
 End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = 27 Then
                   cmdClose_Click
            End If
End Sub

 

 

Private Sub datPrimaryRs_Reposition()
           ' datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
End Sub

 
Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 13 Then
               'cmdAdd_Click
            ElseIf KeyCode = 27 Then
                   cmdClose_Click
            End If
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdAdd_Click
End If

End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
   KeyCode = 0
    cmdClose_Click
End If

End Sub

Private Sub Form_Activate()
           Text1.SetFocus
           datPrimaryRs.RecordSource = "SELECT * FROM FORNECEDORES WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
           datPrimaryRs.Refresh
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eroroei
If KeyCode = 27 Then
   KeyCode = 0
    cmdClose_Click
End If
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
