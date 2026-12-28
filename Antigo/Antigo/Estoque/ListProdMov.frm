VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ListProdMov 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Mercadorias em estoque"
   ClientHeight    =   2850
   ClientLeft      =   45
   ClientTop       =   5370
   ClientWidth     =   11475
   ForeColor       =   &H00000000&
   Icon            =   "ListProdMov.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2850
   ScaleWidth      =   11475
   ShowInTaskbar   =   0   'False
   Begin MSDataGridLib.DataGrid Gradedeprodutos 
      Bindings        =   "ListProdMov.frx":1CFA
      Height          =   2130
      Left            =   5710
      TabIndex        =   4
      Top             =   105
      Width           =   5640
      _ExtentX        =   9948
      _ExtentY        =   3757
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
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
         DataField       =   "cor"
         Caption         =   "Cor"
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
         DataField       =   "tamanho"
         Caption         =   "Tamanho"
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
         DataField       =   "precocompra"
         Caption         =   "Pr.Compra"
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
         DataField       =   "estoqueinicial"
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
      BeginProperty Column04 
         DataField       =   "referencia"
         Caption         =   "Referencia"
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
            ColumnWidth     =   975,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   780,095
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1349,858
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ListProdMov.frx":1D17
      Height          =   2130
      Left            =   90
      TabIndex        =   3
      Top             =   105
      Width           =   5640
      _ExtentX        =   9948
      _ExtentY        =   3757
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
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
         DataField       =   "nome"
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
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4275,213
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   390
      Left            =   8400
      Top             =   1800
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      RecordSource    =   "select * from cadproduto where codigo=null order by nome"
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
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   9000
      Top             =   2400
   End
   Begin VB.TextBox Text1 
      Height          =   345
      Left            =   1830
      TabIndex        =   1
      Top             =   2370
      Width           =   2115
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Selecionar Produto"
      Height          =   330
      Left            =   4080
      TabIndex        =   0
      Top             =   2400
      Width           =   1890
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   390
      Left            =   5145
      Top             =   1560
      Visible         =   0   'False
      Width           =   2685
      _ExtentX        =   4736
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin VB.TextBox chaveid 
      DataField       =   "chaveunica"
      DataSource      =   "datPrimaryrs"
      Height          =   345
      Left            =   9480
      TabIndex        =   5
      Top             =   1440
      Visible         =   0   'False
      Width           =   2115
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Procurar Descrição"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   2400
      Width           =   1875
   End
End
Attribute VB_Name = "ListProdMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public NumRegSele As Currency
Public naoletecla  As Integer

Private Sub chaveid_Change()
On Error GoTo eorork
               tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(chaveid)
               tabeladegrades.Refresh
               Exit Sub
eorork:
               MsgBox Err.Description
               
End Sub

Private Sub Command1_Click()
            If tabeladegrades.Recordset.AbsolutePosition > 0 Then
                
                 Unload Me
           
            End If

End Sub

Private Sub datPrimaryRs_Reposition()
             
             
               tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & datPrimaryRs.Recordset!codigo & "'"
               tabeladegrades.Refresh
              naoletecla = 0
         
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjdfkj
If KeyCode = vbKeyRight Then
   gradedeprodutos.SetFocus
End If
 If KeyCode = 13 Then
     RelMovEst.codproduto = datPrimaryRs.Recordset!CHAVEUNICA
     RelMovEst.Text1 = datPrimaryRs.Recordset!codigo & " - " & datPrimaryRs.Recordset!Nome & " << GERAL >> "
                                     
     Command1_Click
 End If
 If KeyCode = 27 Then
     Timer1.Enabled = False
     Unload Me
 End If
 
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 
 Exit Sub
dkjdfkj:
 MsgBox Err.Description
 Resume Next
End Sub



Private Sub Form_Activate()
On Error GoTo erorlfk
             
               tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(chaveid)
               tabeladegrades.Refresh
               
                       
            Text1.SetFocus
      
            Text1 = RelMovEst.Text1
            SendKeys "{end}"
     NumRegSele = 0
     
     Exit Sub
erorlfk:
     MsgBox Err.Description
     
            
             
End Sub


Private Sub Form_Unload(Cancel As Integer)
            If IsNull(MovProdEst.data1.Recordset!descricao) Then
               MovProdEst.data1.Recordset.Delete
               If MovProdEst.data1.Recordset.RecordCount > 0 Then
                 MovProdEst.data1.Recordset.MovePrevious
               End If
            End If
Timer1.Enabled = False

End Sub

Private Sub gradedeprodutos_DblClick()
            Command1_Click
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyLeft Then
               dbgrid1.SetFocus
            End If
            If KeyCode = 13 Then
               RelMovEst.codproduto = tabeladegrades.Recordset!CHAVEUNICA
               RelMovEst.Text1 = tabeladegrades.Recordset!CHAVEUNICA & " - " & datPrimaryRs.Recordset!Nome & "  " & IIf(IsNull(tabeladegrades.Recordset!COR), "", tabeladegrades.Recordset!COR) & "  " & IIf(IsNull(tabeladegrades.Recordset!tamanho), "", tabeladegrades.Recordset!tamanho)
               Command1_Click
            End If
            If KeyCode = 27 Then
   Timer1.Enabled = False
     Unload Me
 End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo eorork
            If KeyAscii = 13 Then
                 RelMovEst.codproduto = datPrimaryRs.Recordset!CHAVEUNICA
     RelMovEst.Text1 = datPrimaryRs.Recordset!codigo & " - " & datPrimaryRs.Recordset!Nome & " << GERAL >> "
    
                Command1_Click
            End If
            Exit Sub
eorork:
            MsgBox Err.Description
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo RJKRJK
If KeyCode = vbKeyRight Then
   gradedeprodutos.SetFocus
End If
            If KeyCode >= 32 Then
                datPrimaryRs.RecordSource = "SELECT * FROM CADPRODUTO WHERE NOME LIKE '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!codigo
                datPrimaryRs.Refresh
                
               With datPrimaryRs.Recordset
                    If .RecordCount = 0 Then
                       Label3 = "Informação inexistente"
                    End If
               End With
            End If
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               dbgrid1.SetFocus
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
            End If
If KeyCode = 27 Then
   Timer1.Enabled = False
     Unload Me
 End If
 Exit Sub
RJKRJK:
 MsgBox Err.Description
End Sub

Private Sub Timer1_Timer()
            gradedeprodutos.Refresh
            Label3 = ""
End Sub
