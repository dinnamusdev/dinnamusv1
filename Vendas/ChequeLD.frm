VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ChequesLD 
   BackColor       =   &H00000000&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Cadastro de Cheques"
   ClientHeight    =   2835
   ClientLeft      =   105
   ClientTop       =   6150
   ClientWidth     =   11175
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2835
   ScaleWidth      =   11175
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   8160
      Picture         =   "ChequeLD.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1965
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   9720
      Picture         =   "ChequeLD.frx":0A74
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1965
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ChequeLD.frx":1676
      Height          =   1830
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11070
      _ExtentX        =   19526
      _ExtentY        =   3228
      _Version        =   393216
      BackColor       =   15400445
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
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   975,118
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1124,787
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   2190,047
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1289,764
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   330
      Left            =   0
      Top             =   1440
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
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
      RecordSource    =   "select * from chequesLD where orc=null"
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
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   855
      Left            =   60
      TabIndex        =   3
      Top             =   1920
      Width           =   11055
   End
End
Attribute VB_Name = "ChequesLD"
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

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        cmdClose_Click
    ElseIf KeyCode = vbKeyF3 Then
        cmdUpdate_Click
    End If
End Sub

Private Sub DBGrid1_OnAddNew()
    datPrimaryrs.Recordset!orc = Orcamento.txtFields(0)
End Sub

Private Sub Form_Activate()
    dbgrid1.SetFocus
    datPrimaryrs.RecordSource = "select * from chequesLd where orc='" & DebitoCliente.datPrimaryrs.Recordset!idunico & "'"
    datPrimaryrs.Refresh
End Sub

Private Sub Form_Unload(Cancel As Integer)
           
            
            
            If datPrimaryrs.Recordset.RecordCount > 0 Then
               datPrimaryrs.Recordset.MoveFirst
               If DebitoCliente.data7.Recordset.RecordCount > 0 Then
                  DebitoCliente.data7.Recordset.MoveFirst
                  While Not DebitoCliente.data7.Recordset.EOF
                        If DebitoCliente.data7.Recordset!controle = DebitoCliente.data5.Recordset!controle Then
                           DebitoCliente.data7.Recordset.Delete
                        End If
                        DebitoCliente.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If DebitoCliente.data7.Recordset.RecordCount > 0 Then
               DebitoCliente.data7.Recordset.MoveLast
               nParcela = DebitoCliente.data7.Recordset!parcela + 1
            Else
               nParcela = 1
            End If
            nTotalCheques = 0
            datPrimaryrs.Recordset.MoveFirst
            While Not datPrimaryrs.Recordset.EOF
                      
                      DebitoCliente.data7.Recordset.AddNew
                      
                      DebitoCliente.data7.Recordset!Codigo = DebitoCliente.datPrimaryrs.Recordset!idunico
                    
                      DebitoCliente.data7.Recordset!parcela = nParcela
                      DebitoCliente.data7.Recordset!Data = datPrimaryrs.Recordset!depositar
                      DebitoCliente.data7.Recordset!valor = datPrimaryrs.Recordset!valor
                      DebitoCliente.data7.Recordset!codcheq = datPrimaryrs.Recordset!parcela
                      DebitoCliente.data7.Recordset!controle = DebitoCliente.data5.Recordset!controle
                      DebitoCliente.data7.Recordset!TIPO = "CH"
                      DebitoCliente.data7.Recordset!Destino = "Cheques Recebidos"
                      DebitoCliente.data7.Recordset.Update
                      
                      nTotalCheques = nTotalCheques + datPrimaryrs.Recordset!valor
                      
                      nParcela = nParcela + 1
                      datPrimaryrs.Recordset.MoveNext
    
                      
            Wend
            
            DebitoCliente.data5.Recordset!valor = nTotalCheques
            DebitoCliente.data5.Recordset.Update
            
            End If
            
End Sub

