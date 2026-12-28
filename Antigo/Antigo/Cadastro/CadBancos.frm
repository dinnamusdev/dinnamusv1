VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDatGrd.ocx"
Begin VB.Form cadbancos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Bancos"
   ClientHeight    =   6060
   ClientLeft      =   4410
   ClientTop       =   2370
   ClientWidth     =   11295
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   11295
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtFields 
      DataField       =   "Codigo"
      DataSource      =   "dtBanco"
      Height          =   285
      Index           =   0
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.TextBox idagencia 
      DataField       =   "chaveunica"
      DataSource      =   "dtAgencias"
      Height          =   285
      Left            =   1710
      TabIndex        =   11
      Top             =   4185
      Visible         =   0   'False
      Width           =   750
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadBancos.frx":0000
      Height          =   1845
      Left            =   2820
      TabIndex        =   8
      Top             =   420
      Width           =   5430
      _ExtentX        =   9578
      _ExtentY        =   3254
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
         DataField       =   "NumeroBanco"
         Caption         =   "Código"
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
         Caption         =   "Nome do Banco"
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
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtBanco 
      Height          =   390
      Left            =   3930
      Top             =   15
      Width           =   3195
      _ExtentX        =   5636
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
      RecordSource    =   "select * from banco"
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   645
      Left            =   7260
      Picture         =   "CadBancos.frx":0016
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5340
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   645
      Left            =   5940
      Picture         =   "CadBancos.frx":0458
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5340
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   4605
      Picture         =   "CadBancos.frx":055A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5340
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      Height          =   645
      Left            =   3285
      Picture         =   "CadBancos.frx":065C
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5325
      Width           =   1095
   End
   Begin VB.TextBox txtFields 
      DataField       =   "nome"
      DataSource      =   "dtBanco"
      Height          =   285
      Index           =   2
      Left            =   6240
      TabIndex        =   3
      Top             =   2355
      Width           =   2010
   End
   Begin VB.TextBox txtFields 
      DataField       =   "NumeroBanco"
      DataSource      =   "dtBanco"
      Height          =   285
      Index           =   1
      Left            =   4185
      TabIndex        =   1
      Top             =   2355
      Width           =   750
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "CadBancos.frx":075E
      Height          =   2385
      Left            =   75
      TabIndex        =   9
      Top             =   2760
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   4207
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Agencias"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "agencia"
         Caption         =   "Agencia"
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
         Caption         =   "Nome da Agencia"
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
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtAgencias 
      Height          =   615
      Left            =   180
      Top             =   5385
      Width           =   2250
      _ExtentX        =   3969
      _ExtentY        =   1085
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
      RecordSource    =   "select * from agencia"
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
   Begin MSDataGridLib.DataGrid DataGrid3 
      Bindings        =   "CadBancos.frx":0777
      Height          =   2385
      Left            =   5685
      TabIndex        =   10
      Top             =   2745
      Width           =   5340
      _ExtentX        =   9419
      _ExtentY        =   4207
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Contas Corrente"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "titular"
         Caption         =   "Titular"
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
         DataField       =   "Numero1"
         Caption         =   "Numero da Conta"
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
            ColumnWidth     =   3240
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtConta 
      Height          =   390
      Left            =   5925
      Top             =   4095
      Width           =   3195
      _ExtentX        =   5636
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
      RecordSource    =   "select * from contacorrente"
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
   Begin VB.Line Line4 
      BorderWidth     =   2
      X1              =   10380
      X2              =   10380
      Y1              =   1260
      Y2              =   2775
   End
   Begin VB.Line Line3 
      BorderWidth     =   2
      X1              =   10350
      X2              =   8250
      Y1              =   1260
      Y2              =   1260
   End
   Begin VB.Line Line2 
      BorderWidth     =   2
      X1              =   705
      X2              =   705
      Y1              =   1245
      Y2              =   2760
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   2805
      X2              =   705
      Y1              =   1245
      Y2              =   1245
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   810
      Left            =   2520
      Top             =   5250
      Width           =   6360
   End
   Begin VB.Label lblLabels 
      Caption         =   "Nome do Banco:"
      Height          =   255
      Index           =   1
      Left            =   4980
      TabIndex        =   2
      Top             =   2400
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      Caption         =   "Código do Banco :"
      Height          =   255
      Index           =   0
      Left            =   2820
      TabIndex        =   0
      Top             =   2385
      Width           =   1815
   End
End
Attribute VB_Name = "cadbancos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub DataGrid2_GotFocus()
On Error GoTo KJDSJKDF

            With dtAgencias.Recordset
                If .RecordCount = 0 Then
                   .AddNew
                End If
                !codbanco = txtFields(0)
                .Update
                .Requery
            End With
            Exit Sub
KJDSJKDF:
            MsgBox Err.Description
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
     
    dtAgencias.Recordset!codbanco = Val(txtFields(0))
    'dtAgencias.Recordset.Update
    
    If DataGrid2.Col < 1 Then
       SendKeys "{RIGHT}"
    Else
        SendKeys "{DOWN}" + "{HOME}"
    End If
    
End If
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    
    'With dtItensGrade.Recordset
     '   If .RecordCount = 0 Then
     '       .AddNew
     '   End If
     '    If Not .EOF Then
     '    !Codigo = Val(txtFields(0))
     '    End If
    '
    
    If dtAgencias.Recordset.AbsolutePosition = dtAgencias.Recordset.RecordCount And DataGrid2.Col = 1 Then
   '    DataGrid3.SetFocus
    End If
    
    'End With
    
End If
End Sub

Private Sub datPrimaryRS_Error(DataErr As Integer, Response As Integer)
MsgBox "Data error event hit err:" & Description
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBGrid1_OnAddNew()
 data1.Recordset!codigo = txtFields(0)
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub dtgrade_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
        
                dtgrade.Caption = "Registro " & dtgrade.Recordset.AbsolutePosition
End Sub

Private Sub dtItensGrade_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
            dtItensGrade.Caption = "Registro " & dtItensGrade.Recordset.AbsolutePosition
End Sub

Private Sub DataGrid2_OnAddNew()
            On Error GoTo eorori
            
            dtAgencias.Recordset!codbanco = Val(txtFields(0))
             
            
            Exit Sub
eorori:
            MsgBox Err.Description
End Sub

Private Sub DataGrid3_GotFocus()
On Error GoTo KJDSJKDF
            dtAgencias.Recordset.Update
            With dtConta.Recordset
                If .RecordCount = 0 Then
                   .AddNew
                End If
                !codagencia = Val(idagencia)
                .Update
               .Requery
                
            End With
            Exit Sub
KJDSJKDF:
            MsgBox Err.Description

End Sub

Private Sub DataGrid3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
     
     
    
    dtAgencias.Recordset.Update
    
    If DataGrid3.Col < 1 Then
       SendKeys "{RIGHT}"
    Else
        SendKeys "{DOWN}" + "{HOME}"
    End If
    
End If
End Sub

Private Sub DataGrid3_OnAddNew()
dtConta.Recordset!codagencia = Val(idagencia)
End Sub

Private Sub Form_Activate()
     
     
           On Error GoTo ERROCGABS
             
             
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
             
                    
            cmdAdd.SetFocus
            
            Exit Sub
ERROCGABS:
            MsgBox Err.Description
            
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

 

Private Sub cmdAdd_Click()
  On Error GoTo AddErr
   With dtBanco.Recordset
               
                 .AddNew
                 
                 txtFields(1).SetFocus
                 
            End With
            With dtAgencias.Recordset
                 .AddNew
            End With
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
With dtBanco.Recordset
 
 nRet = MsgBox("Confirma exclusão do banco ?", vbYesNo, "Cadastro de Bancos")
 If nRet = 6 Then
    .Delete
    If .RecordCount > 0 Then
    .MoveLast
    End If
 End If
 End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
 On Error GoTo UpdateErr
  With dtBanco.Recordset
                     
           nTotal = .RecordCount
           nRegistroatual = .AbsolutePosition
          .Update
         
          .Requery
          If nTotal = nRegistroatual Then
             .MoveLast
          Else
             
             
             .Move nRegistroatual - 1, 1
          End If
End With
With dtAgencias.Recordset
     
     
    
      '!Codbanco = txtFields(0)
      
      
      
End With
        Exit Sub
UpdateErr:
  MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub idagencia_Change()
On Error GoTo eoeoii
            dtConta.RecordSource = "select * from contacorrente where codagencia=" & Val(idagencia)
            dtConta.Refresh
            Exit Sub
eoeoii:
            MsgBox Err.Description
End Sub

Private Sub txtFields_Change(Index As Integer)
            On Error GoTo ERROCGABS
            
            dtAgencias.RecordSource = "select * from agencia where codbanco=" & Val(txtFields(0))
            dtAgencias.Refresh
            
            
            Exit Sub
ERROCGABS:
            MsgBox Err.Description
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
            If Index = 1 Then
               txtFields(2).SetFocus
            ElseIf Index = 2 Then
                    cmdUpdate_Click
                    DataGrid2.SetFocus
                    
                    
                    
            End If
            End If
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub
