VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmServicos 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Tipos de Atendimentos"
   ClientHeight    =   4425
   ClientLeft      =   4350
   ClientTop       =   2850
   ClientWidth     =   7335
   DrawMode        =   12  'Nop
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4425
   ScaleWidth      =   7335
   StartUpPosition =   2  'CenterScreen
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "frmServicos.frx":0000
      Height          =   315
      Left            =   2115
      TabIndex        =   3
      Top             =   2385
      Width           =   2790
      _ExtentX        =   4921
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      BoundColumn     =   "codigo"
      Text            =   ""
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "preco"
      DataSource      =   "datPrimaryRs"
      Height          =   330
      Left            =   2115
      TabIndex        =   4
      Top             =   2715
      Width           =   1890
      _ExtentX        =   3334
      _ExtentY        =   582
      _Version        =   393216
      Format          =   "R$#,##0.00"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   5925
      Picture         =   "frmServicos.frx":0018
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3525
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   4035
      Picture         =   "frmServicos.frx":0C1A
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3525
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   2175
      Picture         =   "frmServicos.frx":1890
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3525
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   315
      Picture         =   "frmServicos.frx":2304
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3525
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmServicos.frx":2EC3
      Height          =   1485
      Left            =   120
      TabIndex        =   12
      Top             =   90
      Width           =   6885
      _ExtentX        =   12144
      _ExtentY        =   2619
      _Version        =   393216
      BackColor       =   12648447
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
         DataField       =   "codigo"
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
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5669,858
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   3135
      Top             =   765
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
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
      RecordSource    =   "select * from tabeladeservicos"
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
   Begin VB.TextBox txtFields 
      DataField       =   "nome"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   2115
      MaxLength       =   50
      TabIndex        =   2
      Top             =   2100
      Width           =   4860
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRS"
      Height          =   315
      Index           =   0
      Left            =   2115
      TabIndex        =   1
      Top             =   1770
      Width           =   1005
   End
   Begin MSAdodcLib.Adodc AdoGrupos 
      Height          =   345
      Left            =   1185
      Top             =   720
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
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
      RecordSource    =   "select * from tabeladeservicos"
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
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "custo"
      DataSource      =   "datPrimaryRs"
      Height          =   330
      Left            =   2115
      TabIndex        =   5
      Top             =   3060
      Width           =   1890
      _ExtentX        =   3334
      _ExtentY        =   582
      _Version        =   393216
      Format          =   "R$#,##0.00"
      PromptChar      =   "_"
   End
   Begin VB.Label lblLabels 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Custo Unit.:"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   15
      Top             =   3135
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Grupo"
      Height          =   255
      Index           =   2
      Left            =   225
      TabIndex        =   14
      Top             =   2445
      Width           =   1815
   End
   Begin VB.Label Label6 
      BackColor       =   &H00C0FFFF&
      Height          =   855
      Left            =   60
      TabIndex        =   13
      Top             =   3495
      Width           =   7230
   End
   Begin VB.Label lblLabels 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Valor do Serviço:"
      Height          =   255
      Index           =   4
      Left            =   225
      TabIndex        =   11
      Top             =   2790
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Nome:"
      Height          =   255
      Index           =   1
      Left            =   225
      TabIndex        =   10
      Top             =   2115
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Código:"
      Height          =   255
      Index           =   0
      Left            =   225
      TabIndex        =   9
      Top             =   1725
      Width           =   1815
   End
End
Attribute VB_Name = "frmServicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
                If KeyAscii = 13 Then
                   txtFields(4).SetFocus
                End If
End Sub

Private Sub chkFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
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

Private Sub cmdAdd_Click()
On Error GoTo askdjask
           
            
            With datPrimaryRs.Recordset
              
                 .AddNew
                 !loja = Form1.lojaAtual.Recordset!Codigo
                 .Update
                 txtFields(0).SetFocus
                 
            End With
            datPrimaryRs.Refresh
            datPrimaryRs.Recordset.MoveLast
            
            
            Exit Sub
askdjask:
            MsgBox Err.Description
            Resume Next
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
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    nRet = MsgBox("Confirma exclusão do tipo de Atendimento ?", vbYesNo + vbInformation, "Tipo de Atendimento")
                    If nRet = 6 Then
                      .Delete
                      .MoveNext
                    End If
                 End If
            End With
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
On Error GoTo DFKDFJK

            With datPrimaryRs.Recordset
               .Update
            End With
            
            
            
            Exit Sub
            
DFKDFJK:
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

Private Sub DataCombo1_LostFocus()
On Error GoTo fkdjfkdj

If Len(Trim(DataCombo1.BoundText)) > 0 And datPrimaryRs.Recordset.RecordCount > 0 And datPrimaryRs.Recordset.AbsolutePosition > 0 Then
   If IsNumeric(DataCombo1.BoundText) Then
      
      datPrimaryRs.Recordset!CODGRUPO = DataCombo1.BoundText
      datPrimaryRs.Recordset.Update
   End If
End If


Exit Sub
fkdjfkdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Load()
On Error GoTo jdhsjh
        datPrimaryRs.RecordSource = "select * from tabeladeservicos where loja=" & Form1.lojaAtual.Recordset!Codigo
        datPrimaryRs.Refresh
        AdoGrupos.RecordSource = "select * from gruposervico where loja=" & Form1.lojaAtual.Recordset!Codigo
        AdoGrupos.Refresh
Exit Sub
jdhsjh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo sdkjskj

If Index = 0 And datPrimaryRs.Recordset.RecordCount > 0 And datPrimaryRs.Recordset.AbsolutePosition > 0 Then
   If Not IsNull(datPrimaryRs.Recordset!CODGRUPO) Then DataCombo1.BoundText = datPrimaryRs.Recordset!CODGRUPO
Else
   DataCombo1 = ""
End If

Exit Sub
sdkjskj:
MsgBox Err.Description
Resume Next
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
