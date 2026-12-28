VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmvendedor 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Vendedor"
   ClientHeight    =   4755
   ClientLeft      =   4350
   ClientTop       =   2850
   ClientWidth     =   7320
   DrawMode        =   12  'Nop
   Icon            =   "frmvendedor.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4755
   ScaleWidth      =   7320
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame3 
      Height          =   4575
      Left            =   5880
      TabIndex        =   15
      Top             =   0
      Width           =   1335
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   100
         Picture         =   "frmvendedor.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   3375
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   100
         Picture         =   "frmvendedor.frx":28FC
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   2370
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   100
         Picture         =   "frmvendedor.frx":3572
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   1365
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
         Left            =   120
         Picture         =   "frmvendedor.frx":3FE6
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   4425
         Left            =   10
         TabIndex        =   20
         Top             =   120
         Width           =   1260
      End
   End
   Begin VB.Frame Frame1 
      ForeColor       =   &H00000000&
      Height          =   2895
      Left            =   120
      TabIndex        =   1
      Top             =   1680
      Width           =   5590
      Begin VB.TextBox txtFields 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Index           =   6
         Left            =   4200
         PasswordChar    =   "*"
         TabIndex        =   22
         Top             =   2415
         Width           =   1215
      End
      Begin VB.TextBox txtFields 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Index           =   5
         Left            =   4200
         PasswordChar    =   "*"
         TabIndex        =   21
         Top             =   2415
         Width           =   1215
      End
      Begin VB.TextBox txtFields 
         DataField       =   "senha"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         IMEMode         =   3  'DISABLE
         Index           =   3
         Left            =   2040
         PasswordChar    =   "*"
         TabIndex        =   13
         Top             =   2415
         Width           =   1260
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codigo"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   0
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   240
         Width           =   1005
      End
      Begin VB.TextBox txtFields 
         DataField       =   "nome"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   1
         Left            =   2040
         TabIndex        =   5
         Top             =   675
         Width           =   3375
      End
      Begin VB.TextBox txtFields 
         DataField       =   "comissao"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   2
         Left            =   2040
         TabIndex        =   4
         Top             =   1110
         Width           =   1050
      End
      Begin VB.CheckBox chkFields 
         DataField       =   "bloqueia"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   3
         Left            =   2040
         TabIndex        =   3
         Top             =   1545
         Width           =   3375
      End
      Begin VB.TextBox txtFields 
         DataField       =   "motivo"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   4
         Left            =   2040
         TabIndex        =   2
         Top             =   1980
         Width           =   3375
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Confirme:"
         Height          =   195
         Index           =   6
         Left            =   3422
         TabIndex        =   14
         Top             =   2460
         Width           =   660
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Senha:"
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   12
         Top             =   2460
         Width           =   510
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   540
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   10
         Top             =   675
         Width           =   465
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "% Comissão:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   1110
         Width           =   885
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bloqueia vendedor?:"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   8
         Top             =   1545
         Width           =   1470
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Motivo do Bloqueio:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   7
         Top             =   1980
         Width           =   1410
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmvendedor.frx":4BA5
      Height          =   1485
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   2619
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
            ColumnWidth     =   4320
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   4440
      Top             =   1560
      Visible         =   0   'False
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
      RecordSource    =   "select * from vendedor WHERE CODIGO=NULL"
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
End
Attribute VB_Name = "frmvendedor"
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
            cAtual = datPrimaryRs.RecordSource
            datPrimaryRs.RecordSource = "select max(cast(codigo as int)) as nMaiorVendedor from vendedor WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
            datPrimaryRs.Refresh
            
            nCodigoMaior = IIf(IsNull(datPrimaryRs.Recordset!nMaiorVendedor), 1, datPrimaryRs.Recordset!nMaiorVendedor + 1)
            datPrimaryRs.RecordSource = cAtual
            datPrimaryRs.Refresh
            
            With datPrimaryRs.Recordset
              
                 .AddNew
                 !Codigo = nCodigoMaior
                 !LOJA = Form1.lojaAtual.Recordset!Codigo
                 txtFields(0).SetFocus
                 .Update
            End With
            
            
            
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
On Error GoTo KKFJDKJ
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    nRet = MsgBox("Confirma exclusão do vendedor", vbYesNo, "Vendedores")
                    If nRet = 6 Then
                        
                      .Delete
                      .MoveNext
                      txtFields(0) = ""
                    End If
                 End If
            End With
            
            datPrimaryRs.Refresh
            
Exit Sub
KKFJDKJ:
MsgBox Err.Description
Resume Next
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
        .MoveLast
    End With
    txtFields(5).Text = ""
    txtFields(6).Text = ""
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

Private Sub Form_Activate()
On Error GoTo DFKJFDKJ

nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If


datPrimaryRs.RecordSource = "SELECT * FROM VENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
datPrimaryRs.Refresh
Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
            If Index = 3 Then
               If Len(Trim(txtFields(3))) > 0 Then
                  lblLabels(6) = "Senha Atual"
                  txtFields(5).Visible = True
                  txtFields(5).SetFocus
                  txtFields(6).Visible = False
               End If
            End If
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Index >= 0 And Index <= 1 Then
                  If Index = 0 Then
                    If Len(Trim(txtFields(0))) = 0 Then
                        MsgBox "Campo codigo não pode ser vazio"
                        Exit Sub
                    End If
                  End If
                  txtFields(Index + 1).SetFocus
               ElseIf Index = 2 Then
                     If CCur(IIf(Len(Trim(txtFields(2))) = 0, 0, txtFields(2))) > 100 Then
                        MsgBox "Valor de Comissão invalida!!!", vbInformation
                        txtFields(2) = 0
                        Exit Sub
                     End If
                      chkFields(3).SetFocus
               ElseIf Index = 4 Then
                      txtFields(3).SetFocus
               ElseIf Index = 3 Then
                      txtFields(6).Visible = True
                      txtFields(5).Visible = False
                      lblLabels(6) = "Confere"
                      txtFields(6) = ""
                      txtFields(6).SetFocus
               ElseIf Index = 6 Then
                      If Trim(UCase(txtFields(3))) <> Trim(UCase(txtFields(6))) Then
                         MsgBox "Senha não confere", vbExclamation, "Cadastro de usuários"
                         txtFields(6) = ""
                         txtFields(6).SetFocus
                      Else
                         cmdUpdate.SetFocus
                      End If
               ElseIf Index = 5 Then
                      If Trim(UCase(txtFields(4))) <> Trim(UCase(txtFields(5))) Then
                         MsgBox "Senha Atual não confere. Tente novamente", vbExclamation, "Cadastro de Usuários"
                         txtFields(5).SetFocus
                      Else
                          txtFields(4) = ""
                          txtFields(4).SetFocus
                          txtFields(5) = ""
                      End If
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
