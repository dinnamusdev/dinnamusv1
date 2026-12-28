VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ChequesOrc3 
   BackColor       =   &H00000000&
   Caption         =   "Cadastro de Cheques"
   ClientHeight    =   2745
   ClientLeft      =   105
   ClientTop       =   6195
   ClientWidth     =   11040
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2745
   ScaleWidth      =   11040
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ChequeOrc3.frx":0000
      Height          =   1710
      Left            =   45
      TabIndex        =   2
      Top             =   165
      Width           =   10830
      _ExtentX        =   19103
      _ExtentY        =   3016
      _Version        =   393216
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "depositar"
         Caption         =   "Vencto."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "numerocheque"
         Caption         =   "Nr.Cheque"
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
         DataField       =   "banco"
         Caption         =   "Banco"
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
         DataField       =   "Agencia1"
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
      BeginProperty Column05 
         DataField       =   "conta"
         Caption         =   "Conta"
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
      BeginProperty Column06 
         DataField       =   "titular"
         Caption         =   "Fornecedor"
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
      BeginProperty Column07 
         DataField       =   "cpftitular"
         Caption         =   "CPF Titular"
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
         EndProperty
         BeginProperty Column03 
         EndProperty
         BeginProperty Column04 
         EndProperty
         BeginProperty Column05 
         EndProperty
         BeginProperty Column06 
         EndProperty
         BeginProperty Column07 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   480
      Left            =   90
      Top             =   2055
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   847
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from chequespedido where orc=null"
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
      Left            =   9705
      Picture         =   "ChequeOrc3.frx":001B
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1980
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   8430
      Picture         =   "ChequeOrc3.frx":045D
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1995
      Width           =   1095
   End
End
Attribute VB_Name = "ChequesOrc3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdd_Click()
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
   With datPrimaryrs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
                    nRet = MsgBox("Confirma exclusão do tipo de documento?", vbYesNo, "Tipos de Documentos")
                    If nRet = 6 Then
                      .Delete
                      .MoveNext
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

    With datPrimaryrs.Recordset
                 If .AbsolutePosition + 1 > 0 Then
                     datPrimaryrs.Recordset.Update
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

Private Sub datPrimaryRs_Reposition()
            datPrimaryrs.Caption = "Registro " & datPrimaryrs.Recordset.AbsolutePosition + 1
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If dbgrid1.Col <= 6 Then
              SendKeys "{right}"
           Else
              SendKeys "{home}" + "{down}"
           End If
        End If
       
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyEscape Then
                   cmdClose_Click
        End If
End Sub

Private Sub DBGrid1_OnAddNew()
            datPrimaryrs.Recordset!orc = PedidoRegistrar.txtFields(0)
End Sub

Private Sub Form_Activate()
            dbgrid1.SetFocus

            datPrimaryrs.RecordSource = "select * from chequespedido where orc='" & PedidoRegistrar.txtFields(0) & "'"
            datPrimaryrs.Refresh
          
End Sub

Private Sub Form_Unload(Cancel As Integer)
           
            
            
            If datPrimaryrs.Recordset.RecordCount > 0 Then
               datPrimaryrs.Recordset.MoveFirst
               If PedidoRegistrar.data7.Recordset.RecordCount > 0 Then
                  PedidoRegistrar.data7.Recordset.MoveFirst
                  While Not PedidoRegistrar.data7.Recordset.EOF
                        If PedidoRegistrar.data7.Recordset!controle = PedidoRegistrar.data5.Recordset!controle Then
                           PedidoRegistrar.data7.Recordset.Delete
                        End If
                        PedidoRegistrar.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If PedidoRegistrar.data7.Recordset.RecordCount > 0 Then
               PedidoRegistrar.data7.Recordset.MoveLast
               nParcela = PedidoRegistrar.data7.Recordset!parcela + 1
            Else
               nParcela = 1
            End If
            nTotalCheques = 0
            datPrimaryrs.Recordset.MoveFirst
            While Not datPrimaryrs.Recordset.EOF
                      
                      PedidoRegistrar.data7.Recordset.AddNew
                      
                      PedidoRegistrar.data7.Recordset!codigo = PedidoRegistrar.txtFields(0)
                    
                      PedidoRegistrar.data7.Recordset!parcela = nParcela
                      PedidoRegistrar.data7.Recordset!Data = datPrimaryrs.Recordset!depositar
                      PedidoRegistrar.data7.Recordset!valor = datPrimaryrs.Recordset!valor
                      PedidoRegistrar.data7.Recordset!codcheq = datPrimaryrs.Recordset!parcela
                      PedidoRegistrar.data7.Recordset!controle = PedidoRegistrar.data5.Recordset!controle
                      PedidoRegistrar.data7.Recordset!tipo = "CH"
                      PedidoRegistrar.data7.Recordset!destino = "Cheques Recebidos"
                      PedidoRegistrar.data7.Recordset.Update
                      
                      nTotalCheques = nTotalCheques + datPrimaryrs.Recordset!valor
                      
                      nParcela = nParcela + 1
                      datPrimaryrs.Recordset.MoveNext
    
                      
            Wend
            
            PedidoRegistrar.data5.Recordset!valor = nTotalCheques
            PedidoRegistrar.data5.Recordset.Update
            
            End If
            
End Sub
