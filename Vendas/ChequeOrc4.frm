VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ChequesOrc4 
   BackColor       =   &H00000000&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Cadastro de Cheques"
   ClientHeight    =   2835
   ClientLeft      =   60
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
      Left            =   8100
      Picture         =   "ChequeOrc4.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1965
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   9660
      Picture         =   "ChequeOrc4.frx":0A74
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1965
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ChequeOrc4.frx":1676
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
            ColumnWidth     =   1289,764
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1904,882
         EndProperty
         BeginProperty Column07 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   330
      Left            =   0
      Top             =   1320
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
      RecordSource    =   "select * from chequesorcamento where orc=null"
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
      Left            =   75
      TabIndex        =   3
      Top             =   1920
      Width           =   11055
   End
End
Attribute VB_Name = "ChequesOrc4"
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
   With datPrimaryRs.Recordset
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

    With datPrimaryRs.Recordset
                 If .AbsolutePosition + 1 > 0 Then
                     datPrimaryRs.Recordset.Update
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
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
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
        End If
End Sub

Private Sub DBGrid1_OnAddNew()
            datPrimaryRs.Recordset!orc = unificacao.txtFields(0)
End Sub

Private Sub Form_Activate()
On Error GoTo ksjdkjs

        If unificacao.data5.Recordset.AbsolutePosition > 0 Then
            dbgrid1.SetFocus
            datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & unificacao.txtFields(0) & "U' and controle='" & unificacao.data5.Recordset.Fields("controle").Value & "'"
            datPrimaryRs.Refresh
        
        End If
        
Exit Sub
ksjdkjs:
MsgBox Err.Description
          
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Erro
            If datPrimaryRs.Recordset.RecordCount > 0 Then
               datPrimaryRs.Recordset.MoveFirst
               If unificacao.data7.Recordset.RecordCount > 0 Then
                  unificacao.data7.Recordset.MoveFirst
                  While Not unificacao.data7.Recordset.EOF
                        If unificacao.data7.Recordset!controle = unificacao.data5.Recordset!controle Then
                           unificacao.data7.Recordset.Delete
                        End If
                        unificacao.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If unificacao.data7.Recordset.RecordCount > 0 Then
               unificacao.data7.Recordset.MoveLast
               nParcela = unificacao.data7.Recordset!parcela + 1
            Else
               nParcela = 1
            End If
            nTotalCheques = 0
            datPrimaryRs.Recordset.MoveFirst
            While Not datPrimaryRs.Recordset.EOF
                      unificacao.data7.Recordset.AddNew
                      unificacao.data7.Recordset!idunico = GerarNovoCodigoTabela(unificacao.data7.ConnectionString, "parcorc")
                      unificacao.data7.Recordset!Codigo = unificacao.txtFields(0)
                      unificacao.data7.Recordset!parcela = nParcela
                      unificacao.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      unificacao.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      unificacao.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      unificacao.data7.Recordset!controle = unificacao.data5.Recordset!controle
                      unificacao.data7.Recordset!TIPO = "CH"
                      unificacao.data7.Recordset!destino = "Cheques Recebidos"
                      unificacao.data7.Recordset.Update
                      nTotalCheques = nTotalCheques + datPrimaryRs.Recordset!valor
                      nParcela = nParcela + 1
                      datPrimaryRs.Recordset.MoveNext
            Wend
            unificacao.data5.Recordset!valor = nTotalCheques
            unificacao.data5.Recordset.Update
            
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
