VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form Adminstradoras 
   Caption         =   "Administradoras"
   ClientHeight    =   6315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8475
   LinkTopic       =   "Form3"
   ScaleHeight     =   6315
   ScaleWidth      =   8475
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtFields 
      DataField       =   "chaveunica"
      DataSource      =   "dtAdm"
      Height          =   285
      Index           =   2
      Left            =   3765
      TabIndex        =   11
      Top             =   90
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.Frame Frame1 
      Height          =   600
      Left            =   90
      TabIndex        =   6
      Top             =   2520
      Width           =   8175
      Begin VB.TextBox txtFields 
         DataField       =   "CodigoAdm"
         DataSource      =   "dtAdm"
         Height          =   285
         Index           =   0
         Left            =   735
         TabIndex        =   10
         Top             =   225
         Width           =   705
      End
      Begin VB.TextBox txtFields 
         DataField       =   "NomeAdm"
         DataSource      =   "dtAdm"
         Height          =   285
         Index           =   1
         Left            =   3375
         TabIndex        =   7
         Top             =   225
         Width           =   4725
      End
      Begin VB.Label lblLabels 
         Caption         =   "Código :"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   210
         Width           =   780
      End
      Begin VB.Label lblLabels 
         Caption         =   "Nome da Administradora"
         Height          =   255
         Index           =   1
         Left            =   1590
         TabIndex        =   8
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      Height          =   645
      Left            =   1635
      Picture         =   "Adminstradoras.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5610
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   2955
      Picture         =   "Adminstradoras.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5625
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   645
      Left            =   4290
      Picture         =   "Adminstradoras.frx":0204
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5625
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   645
      Left            =   5610
      Picture         =   "Adminstradoras.frx":0306
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5625
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Adminstradoras.frx":0748
      Height          =   1845
      Left            =   105
      TabIndex        =   0
      Top             =   615
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   3254
      _Version        =   393216
      AllowUpdate     =   0   'False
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
         DataField       =   "CodigoAdm"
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
         DataField       =   "NomeAdm"
         Caption         =   "Nome da Administradora"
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
   Begin MSAdodcLib.Adodc dtAdm 
      Height          =   570
      Left            =   90
      Top             =   15
      Width           =   2910
      _ExtentX        =   5133
      _ExtentY        =   1005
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
      RecordSource    =   "select * from Administradora"
      Caption         =   ""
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
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "Adminstradoras.frx":075C
      Height          =   2385
      Left            =   195
      TabIndex        =   5
      Top             =   3195
      Width           =   8085
      _ExtentX        =   14261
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
      Caption         =   "Cartões da Adminstradora"
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "CodigoCartao"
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
         Caption         =   "Nome do Cartão"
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
         DataField       =   "PercAvista"
         Caption         =   "% À Vista"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "PercAprazo"
         Caption         =   "% A Prazo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "Intervalo"
         Caption         =   "Intervalo (Dias)"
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
         BeginProperty Column02 
            Alignment       =   1
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Cartao 
      Height          =   390
      Left            =   990
      Top             =   4740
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
      RecordSource    =   "select * from cartoes"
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
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   750
      Left            =   5445
      Top             =   5580
      Width           =   1560
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   750
      Left            =   1305
      Top             =   5580
      Width           =   5670
   End
End
Attribute VB_Name = "Adminstradoras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdd_Click()
On Error GoTo AddErr
   With dtAdm.Recordset
                
                
                If Cartao.Recordset.RecordCount > 0 Then
                    
                    Cartao.Refresh
                    Cartao.Recordset.MoveFirst
                End If
                If .RecordCount = 0 Then
                    nCodigo = 1
                     
                     
                Else
                    
                    .MoveLast
                    nCodigo = !codigoadm + 1
                    
                End If
                
                 .AddNew
                 
                txtFields(1).SetFocus
                
                 
            End With
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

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

Private Sub cmdClose_Click()
Unload Me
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

Private Sub cmdDelete_Click()
 On Error GoTo DeleteErr
With dtAdm.Recordset
 
 nRet = MsgBox("Confirma exclusão da Administradora ?", vbYesNo, "Cadastro de Grades")
 If nRet = 6 Then
    If .RecordCount > 0 Then
      .Update
       .Delete
       
       If .RecordCount > 0 Then
          .MoveLast
        End If
       
       dtAdm.Refresh
       Cartao.Refresh
        
      
    End If
 End If
 End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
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

Private Sub cmdUpdate_Click()
 On Error GoTo UpdateErr
  With dtAdm.Recordset
            If .RecordCount = 0 Then
                Exit Sub
            End If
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
With Cartao.Recordset
     
        
      If .RecordCount > 0 Then
          .MoveLast
          .Update
          SendKeys "{down}"
          
    End If
      

      
      
      
End With
        Exit Sub
UpdateErr:
  MsgBox Err.Description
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

Private Sub DataGrid2_GotFocus()
On Error GoTo sdkjasdks
            With Cartao.Recordset
                 If .RecordCount = 0 Then
                     .AddNew
                     
                     !codigoadm = Val(txtFields(0))
                     .Update
                 End If
            End With
            Exit Sub
sdkjasdks:
            MsgBox Err.Description
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
On Error GoTo erooroir
If KeyAscii = 13 Then
    
    With Cartao.Recordset
         .Update
          
       
    
       
    
    End With
    If DataGrid2.Col = 4 Then
        SendKeys "{down}" + "{home}" + "{right}"
    ElseIf DataGrid2.Col < 4 Then
           
           SendKeys "{right}"
          
    
       
        
       
    End If
End If
Exit Sub
erooroir:
MsgBox Err.Description
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub DataGrid2_OnAddNew()
On Error GoTo erroaidasd
            Cartao.Recordset!codigoadm = Val(txtFields(0))
            
            Exit Sub
erroaidasd:
            MsgBox Err.Description
End Sub


Private Sub Form_Activate()

nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

cmdAdd.SetFocus

End Sub

Private Sub txtFields_Change(Index As Integer)
            If Index = 2 Then
                Cartao.RecordSource = "select * from cartoes where codigoadm=" & Val(txtFields(2))
                Cartao.Refresh
            End If
            
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
    If Index = 1 Then
        cmdUpdate_Click
        With Cartao.Recordset
            If .RecordCount > 0 Then
               '.MoveFirst
            End If
            
        End With
        DataGrid2.SetFocus
        DataGrid2.Col = 1
    End If
End If
End Sub
