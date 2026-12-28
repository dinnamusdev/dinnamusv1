VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form SaidaRapidaCx 
   BackColor       =   &H00C0FFFF&
   Caption         =   "Controle de Saídas do Caixa"
   ClientHeight    =   3780
   ClientLeft      =   3150
   ClientTop       =   5265
   ClientWidth     =   8880
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   8880
   Begin VB.CommandButton Command1 
      Caption         =   "Re&Imprimir "
      Height          =   645
      Left            =   5835
      Picture         =   "SaidaRapidaDoCaixa.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   3045
      Width           =   1095
   End
   Begin MSComDlg.CommonDialog Impressora 
      Left            =   6870
      Top             =   2205
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   345
      Left            =   3510
      Top             =   2325
      Width           =   2520
      _ExtentX        =   4445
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
      RecordSource    =   "select * from caixa where codigo=null ORDER BY DESCRICAO"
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
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   7095
      TabIndex        =   9
      Top             =   75
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   0
      Left            =   1455
      TabIndex        =   5
      Top             =   120
      Width           =   900
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   645
      Left            =   7680
      Picture         =   "SaidaRapidaDoCaixa.frx":066A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3060
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   645
      Left            =   3937
      Picture         =   "SaidaRapidaDoCaixa.frx":0AAC
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3045
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   2051
      Picture         =   "SaidaRapidaDoCaixa.frx":0BAE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3060
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      Height          =   645
      Left            =   165
      Picture         =   "SaidaRapidaDoCaixa.frx":0CB0
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3045
      Width           =   1095
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "valor"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   1455
      TabIndex        =   10
      Top             =   2385
      Width           =   1680
      _ExtentX        =   2963
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "SaidaRapidaDoCaixa.frx":0DB2
      DataField       =   "conta"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   1455
      TabIndex        =   11
      Top             =   660
      Width           =   2250
      _ExtentX        =   3969
      _ExtentY        =   556
      _Version        =   393216
      Locked          =   -1  'True
      ListField       =   "conta"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc plano 
      Height          =   345
      Left            =   7155
      Top             =   1365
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
      RecordSource    =   "select * from planodecontas where origem= 'A' order by descricao"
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
   Begin MSDataListLib.DataCombo dbcombo1 
      Bindings        =   "SaidaRapidaDoCaixa.frx":0DC6
      DataField       =   "descricao"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   4800
      TabIndex        =   13
      Top             =   690
      Width           =   3720
      _ExtentX        =   6562
      _ExtentY        =   556
      _Version        =   393216
      Locked          =   -1  'True
      ListField       =   "descricao"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Bindings        =   "SaidaRapidaDoCaixa.frx":0DDA
      DataField       =   "contrapartida"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   1470
      TabIndex        =   16
      Top             =   1230
      Width           =   780
      _ExtentX        =   1376
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "conta"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo3 
      Bindings        =   "SaidaRapidaDoCaixa.frx":0DEE
      DataField       =   "descpartida"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   2235
      TabIndex        =   17
      Top             =   1230
      Width           =   2430
      _ExtentX        =   4286
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "descricao"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo4 
      Bindings        =   "SaidaRapidaDoCaixa.frx":0E02
      DataField       =   "historico"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   1440
      TabIndex        =   19
      Top             =   1785
      Width           =   7020
      _ExtentX        =   12383
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "descricao"
      Text            =   ""
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   3390
      Left            =   8670
      Top             =   -210
      Width           =   585
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   3390
      Left            =   -420
      Top             =   -15
      Width           =   585
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Favorecido"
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
      Height          =   255
      Index           =   9
      Left            =   315
      TabIndex        =   15
      Top             =   1260
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Autorizado"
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
      Height          =   255
      Index           =   8
      Left            =   300
      TabIndex        =   14
      Top             =   1875
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Conta:"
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
      Height          =   255
      Index           =   5
      Left            =   330
      TabIndex        =   12
      Top             =   675
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Valor:"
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
      Height          =   255
      Index           =   4
      Left            =   330
      TabIndex        =   8
      Top             =   2385
      Width           =   1410
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Data:"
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
      Height          =   255
      Index           =   2
      Left            =   5955
      TabIndex        =   7
      Top             =   105
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição:"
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
      Height          =   255
      Index           =   1
      Left            =   3810
      TabIndex        =   6
      Top             =   720
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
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
      Height          =   255
      Index           =   0
      Left            =   330
      TabIndex        =   4
      Top             =   150
      Width           =   1815
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   870
      Left            =   -450
      Top             =   2970
      Width           =   9480
   End
End
Attribute VB_Name = "SaidaRapidaCx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdAdd_Click()
 On Error GoTo AddErr
 
 
  With datPrimaryrs.Recordset
                 
                 .AddNew
                 !Data = Date
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 !inicio = "P"
                 !conta = "1.1"
                 !TIPO = "Saída"
                 !Descricao = "Dinheiro"
                 !VALOR = 0
                 
                 datPrimaryrs.Recordset.Update
                 
                 ncodigo = !codigo
                 
                 
                 datPrimaryrs.RecordSource = "select * from caixa where codigo=" & ncodigo
                 datPrimaryrs.Refresh
                 datPrimaryrs.Recordset.MoveFirst
                 DataCombo2.SetFocus
                 
                 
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
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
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
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
   
   
                 
                 If datPrimaryrs.Recordset.RecordCount > 0 Then
                    nRet = MsgBox("Confirma exclusão do Lançamento do Caixa?", vbYesNo, "Saida Caixa")
                    datPrimaryrs.Refresh
                    With datPrimaryrs.Recordset
                         If nRet = 6 Then
                            .Delete
                         End If
                    End With
                    datPrimaryrs.Refresh
                 End If
            
            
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
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

    If MsgBox("Deseja Emitir o Comprovante de Saída?", vbYesNo, "Controle de Saída") = vbYes Then
       ImprimeRecibo
    End If
    
    With datPrimaryrs.Recordset
          .Update
          .MoveLast
    End With
    datPrimaryrs.RecordSource = "select * from caixa where codigo=null"
    datPrimaryrs.Refresh
    Unload Me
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
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command1_Click()
            On Error GoTo dkdfkj
            
            nRet = InputBox("Informe o numero do CONTROLE:", "Reimprimir")
            If Len(Trim(nRet)) > 0 Then
                datPrimaryrs.RecordSource = "select * from caixa where codigo=" & Val(nRet)
                datPrimaryrs.Refresh
                If datPrimaryrs.Recordset.RecordCount > 0 Then
                   If MsgBox("Deseja reimprimir comprovante ?", vbYesNo, "Reimprimir") = vbYes Then
                      ImprimeRecibo
                   End If
                Else
                   MsgBox "Informação não encontrada"
                End If
            End If
            
            Exit Sub
dkdfkj:
    MsgBox Err.Description
End Sub

Private Sub datPrimaryRs_Reposition()
            datPrimaryrs.Caption = "Registro " & datPrimaryrs.Recordset.AbsolutePosition + 1
End Sub

Private Sub conta_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ksdjskd
If KeyCode = 13 Then
  If Len(Trim(conta)) > 0 Then
     datPrimaryrs.RecordSource = "select * from caixa where conta='" & conta & "'"
     datPrimaryrs.Refresh
  Else
     Descricao.SetFocus
  End If
End If

Exit Sub
ksdjskd:
MsgBox Err.Description

End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dbcombo1.SetFocus
End If
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo dsdkj
If Len(Trim(DataCombo1)) > 0 Then
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where conta='" & DataCombo1 & "' and origem like '[aA]' and loja=" & Form1.lojaAtual.Recordset!codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      dbcombo1 = plano.Recordset!Descricao
      txtFields(3) = plano.Recordset!TIPO
   Else
      MsgBox "Conta não cadastrada ou não e analitica"
      DataCombo1 = ""
      DataCombo1.SetFocus
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
   
End If
Exit Sub
dsdkj:
MsgBox Err.Description
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   DataCombo3.SetFocus
End If
End Sub

Private Sub DataCombo2_LostFocus()
On Error GoTo dsdkj
If Len(Trim(DataCombo2)) > 0 Then
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where conta='" & DataCombo2 & "' and origem like '[aA]' and loja=" & Form1.lojaAtual.Recordset!codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      DataCombo3 = plano.Recordset!Descricao
      
   Else
      MsgBox "Conta não cadastrada ou não e analitica"
      DataCombo2 = ""
      DataCombo2.SetFocus
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
Else

    DataCombo3.SetFocus
End If
Exit Sub
dsdkj:
MsgBox Err.Description

End Sub

Private Sub DataCombo3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   DataCombo4.SetFocus
End If
End Sub

Private Sub DataCombo3_LostFocus()
On Error GoTo dsdkj
 
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where descricao='" & DataCombo3 & "' and origem like '[Aa]' and loja=" & Form1.lojaAtual.Recordset!codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      DataCombo2 = plano.Recordset!conta
      
   Else
      
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
   
 
Exit Sub
dsdkj:
MsgBox Err.Description
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
On Error GoTo kjdfkjd

If KeyAscii = 13 Then
   datPrimaryrs.RecordSource = "select * from caixa where data>='" & Format(datai, "m/d/yy") & "' and data <='" & Format(dataf, "m/d/yy") & "'"
   datPrimaryrs.Refresh
   DataGrid1.SetFocus

End If


Exit Sub
kjdfkjd:
MsgBox Err.Description
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dataf.SetFocus
End If
End Sub

Private Sub DataCombo4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   MaskEdBox2.SetFocus
End If
End Sub

Private Sub DataCombo4_LostFocus()
     If Len(Trim(DataCombo4)) = 0 Then
        DataCombo4 = "Liberado"
     End If
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtFields(1).SetFocus
End If
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo dsdkj
 
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where descricao='" & dbcombo1 & "' and origem like '[Aa]' and loja=" & Form1.lojaAtual.Recordset!codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      DataCombo1 = plano.Recordset!conta
      txtFields(3) = plano.Recordset!TIPO
   Else
      If Len(Trim(DataCombo1)) = 0 Then
         MsgBox "Para fazer um lançamento no caixa e necessário informa uma conta", vbInformation
         dbcombo1 = ""
         dbcombo1.SetFocus
      End If
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
   
 
Exit Sub
dsdkj:
MsgBox Err.Description
End Sub

Private Sub descricao_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ksdjskd
If KeyCode >= 32 Then
  If Len(Trim(Descricao)) > 0 Then
     datPrimaryrs.RecordSource = "select * from caixa where descricao like '" & Descricao & "%' order by data"
     datPrimaryrs.Refresh
  End If
End If
If KeyCode = 13 Then
   datai.SetFocus
End If

Exit Sub
ksdjskd:
MsgBox Err.Description
End Sub

Private Sub doc_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ksdjskd
If KeyCode = 13 Then
  If Len(Trim(doc)) > 0 Then
     datPrimaryrs.RecordSource = "select * from caixa where codigoorc ='" & doc & "'"
     datPrimaryrs.Refresh
  Else
     conta.SetFocus
  End If
End If

Exit Sub
ksdjskd:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
            cmdAdd.SetFocus
End Sub

Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.SelStart = 0
            MaskEdBox1.SelLength = Len(MaskEdBox1)
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(3).SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.SelStart = 0
MaskEdBox2.SelLength = Len(MaskEdBox2)
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               cmdUpdate.SetFocus
            End If
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
txtFields(Index).SelStart = 0
txtFields(Index).SelLength = Len(txtFields(Index))

End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Index = 0 Then
                  dbcombo1.SetFocus
               ElseIf Index = 1 Then
                      MaskEdBox2.SetFocus
                      
               ElseIf Index = 3 Then
                    
                      DataCombo2.SetFocus
               End If
            End If
            If Index = 3 Then
              KeyAscii = Asc(UCase(Chr(KeyAscii)))
            End If
            
End Sub

Private Sub txtFields_LostFocus(Index As Integer)
            If Index = 3 And IsNull(txtFields(3)) = False Then
            
               If Left(UCase(txtFields(3)), 1) <> "E" And Left(UCase(txtFields(3)), 1) <> "S" Then
                  MsgBox "Conteudo do Campo invalido !!!", vbCritical, "Caixa"
                  txtFields(3).SetFocus
               End If
            End If
            If Index = 3 Then
               txtFields(3) = IIf(Left(UCase(txtFields(3)), 1) = "E", "Entrada", "Saída")
            End If

End Sub


Private Sub ImprimeRecibo()
On Error GoTo eorjkrj
         
        Impressora.ShowPrinter
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
         
         
         'printer.Port=
         
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
          
        
         Printer.Print cNomeEmpresaAtiva
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cEndeEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Fone: " & cFoneEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-----** C O N T R O L E  D E  S A Í D A **------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Controle   : " & txtFields(0)
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Favorecido : " & DataCombo3
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "DATA       : " & MaskEdBox1
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "VALOR      : R$ " & Format(MaskEdBox2, "###0.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------******* " & Trim(Form1.lojaAtual.Recordset!nome) & " *******----------"
         Printer.CurrentY = Printer.CurrentY + 10
         If UCase(Trim(DataCombo4)) <> "LIBERADO" Then
            Printer.Print "LIBERADO POR :" & DataCombo4
         End If
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "


         Printer.EndDoc
         
         
         
Exit Sub
eorjkrj:
MsgBox Err.Description
End Sub

