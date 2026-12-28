VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ConsAPagar 
   BackColor       =   &H00000000&
   Caption         =   "Baixas do Titulo"
   ClientHeight    =   4725
   ClientLeft      =   1980
   ClientTop       =   3675
   ClientWidth     =   9510
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "ConsAPagar.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4725
   ScaleWidth      =   9510
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtObs 
      DataField       =   "obs"
      DataSource      =   "tabela"
      Height          =   2100
      Left            =   4260
      MultiLine       =   -1  'True
      TabIndex        =   18
      Top             =   2460
      Width           =   5115
   End
   Begin VB.TextBox cliente 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   4035
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   525
      Width           =   5385
   End
   Begin VB.TextBox titulo 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   975
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   180
      Width           =   1455
   End
   Begin VB.TextBox digito 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2460
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   180
      Width           =   570
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Pagamentos - F10"
      Height          =   990
      Left            =   135
      Picture         =   "ConsAPagar.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2295
      Width           =   1905
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00DBEDF2&
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   310
      Left            =   7935
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   120
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00404040&
      Caption         =   "Situação do Titulo"
      ForeColor       =   &H00FFFFFF&
      Height          =   1395
      Left            =   120
      TabIndex        =   3
      Top             =   3330
      Width           =   3990
      Begin MSMask.MaskEdBox totalpago 
         Height          =   315
         Left            =   2430
         TabIndex        =   4
         Top             =   300
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   -2147483643
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox totalapagar 
         Height          =   315
         Left            =   2430
         TabIndex        =   5
         Top             =   615
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   255
         ForeColor       =   -2147483643
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataresto 
         Height          =   315
         Left            =   2430
         TabIndex        =   6
         Top             =   945
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   255
         ForeColor       =   -2147483643
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor(es) Pago(s)"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   195
         TabIndex        =   9
         Top             =   345
         Width           =   2205
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor(es) a Pagar"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   165
         TabIndex        =   8
         Top             =   675
         Width           =   2220
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Data do Pagto. Restante"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   225
         TabIndex        =   7
         Top             =   975
         Width           =   2595
      End
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H000000FF&
      ForeColor       =   &H80000005&
      Height          =   315
      Left            =   975
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   525
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Cancelar Baixa - F9"
      Height          =   990
      Left            =   2190
      Picture         =   "ConsAPagar.frx":3460
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2295
      Width           =   1905
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ConsAPagar.frx":4A77
      Height          =   1155
      Left            =   105
      TabIndex        =   0
      Top             =   960
      Width           =   9300
      _ExtentX        =   16404
      _ExtentY        =   2037
      _Version        =   393216
      BackColor       =   14810879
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "datapagamento"
         Caption         =   "Data Pgto"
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
         DataField       =   "valorsemjuros"
         Caption         =   "Valor S/Juros"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "valorjuros"
         Caption         =   "(+) Juros"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "multa"
         Caption         =   "(+) Multa"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "valorcomjuros"
         Caption         =   "Valor c/ Juros"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "desconto"
         Caption         =   "Desconto"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "valorpago"
         Caption         =   "Valor Pago"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "tipopag"
         Caption         =   "Pago Em"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   1319,811
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1244,976
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1319,811
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1409,953
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc tabela 
      Height          =   330
      Left            =   7740
      Top             =   1785
      Width           =   1470
      _ExtentX        =   2593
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
      RecordSource    =   "select * from baixapag where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Observações"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   4275
      TabIndex        =   19
      Top             =   2190
      Width           =   2790
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Título:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   120
      TabIndex        =   17
      Top             =   232
      Width           =   510
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   3255
      TabIndex        =   16
      Top             =   570
      Width           =   630
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Situação:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   120
      TabIndex        =   15
      Top             =   555
      Width           =   735
   End
End
Attribute VB_Name = "ConsAPagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub cliente_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF10 Then
              Command2_Click
            ElseIf KeyCode = vbKeyF9 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_Click()

Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyF10 Then
              Command1_Click
            ElseIf KeyCode = vbKeyF9 Then
                    Command2_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command1_Click()
'         On Error GoTo EKERKJRK
          If tabela.Recordset.AbsolutePosition <= 0 Then
             Exit Sub
          End If
            If MsgBox("Confirma o cancelamento da BAIXA SELECIONADA ?", vbYesNo, "Contas a Receber") = vbYes Then
               nValorPago = tabela.Recordset!valorpago
               dDataPago = tabela.Recordset!datapagamento
               If tabela.Recordset!tipopag = "Dinheiro" Then
                  PagamentoPag.data5.RecordSource = "select * from caixa where codigo=" & Val(tabela.Recordset!CodigoCaixa)
                  PagamentoPag.data5.Refresh '("codigo='" & tabela.Recordset!codigocaixa & "'")
                  If PagamentoPag.data5.Recordset.RecordCount > 0 Then
                     PagamentoPag.data5.Recordset.MoveFirst
                     PagamentoPag.data5.Recordset.Delete
                  End If
               Else
                  PagamentoPag.cheques.RecordSource = "select * from cheque_emi where chaveid=" & Val(tabela.Recordset!CodigoCaixa)
                  PagamentoPag.cheques.Refresh
                  If PagamentoPag.cheques.Recordset.RecordCount > 0 Then
                     PagamentoPag.cheques.Recordset.MoveFirst
                     PagamentoPag.cheques.Recordset.Delete
                  End If
               End If
               
               tabela.Recordset.Delete
               tabela.Refresh
               
               
              
               If tabela.Recordset.RecordCount = 0 Then
                  aPagar.datPrimaryRs.Recordset!situacao = " "
                  aPagar.datPrimaryRs.Recordset!ValorRestante = aPagar.datPrimaryRs.Recordset!valor
                  
               Else
                  DataRestoPG.Show 1
                  aPagar.datPrimaryRs.Recordset!situacao = "A"
                  aPagar.datPrimaryRs.Recordset!ValorRestante = aPagar.datPrimaryRs.Recordset!ValorRestante + nValorPago
                  aPagar.datPrimaryRs.Recordset!dataresto = DataRestoPG.datarp
                  Unload DataRestoPG
               End If
               aPagar.datPrimaryRs.Recordset.Update
               Unload Me
            End If
            Exit Sub
EKERKJRK:
            MsgBox Err.Description
           
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF10 Then
              Command1_Click
            ElseIf KeyCode = vbKeyF9 Then
                    Command2_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command2_Click()
            PagamentoPag.Show 1
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF10 Then
              Command2_Click
            ElseIf KeyCode = vbKeyF9 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBGrid1_Click()
  If KeyCode = vbKeyF10 Then
              Command2_Click
            ElseIf KeyCode = vbKeyF9 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF10 Then
              Command2_Click
            ElseIf KeyCode = vbKeyF9 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Form_Activate()
On Error GoTo erroactive
            If IsNull(aPagar.datPrimaryRs.Recordset!ValorRestante) Then
               totalapagar = 0
            Else
                    
               totalapagar = aPagar.datPrimaryRs.Recordset!ValorRestante
            End If
            cSituacaoTitulo = aPagar.datPrimaryRs.Recordset!situacao
            If cSituacaoTitulo = "Q" Then
               Text1 = "QUITADO"
               Label6.Visible = False
               dataresto.Visible = False
            ElseIf cSituacaoTitulo = "A" Then
               Text1 = "AMORTIZADO"
               dataresto = aPagar.datPrimaryRs.Recordset!dataresto
               Label6.Visible = True
               dataresto.Visible = True
            Else
               Text1 = "EM ABERTO"
               Label6.Visible = False
               dataresto.Visible = False
            End If
            
            cliente = aPagar.dbcombo1
            titulo = aPagar.txtfields(0)
            digito = aPagar.txtfields(1)
            nCodigoLan = Val(aPagar.txtfields(3))
            tabela.RecordSource = "select * from baixapag where CODIGO=" & nCodigoLan
            tabela.Refresh
            totalpago = 0
            With tabela.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          If Not IsNull(!valorpago) Then
                             NTOTALPAGO = NTOTALPAGO + !valorpago
                          End If
                          .MoveNext
                    Wend
                    .MoveFirst
                 End If
                 
            End With
            totalpago = NTOTALPAGO
            dbgrid1.SetFocus
            Exit Sub
erroactive:
            MsgBox Err.Description
            
End Sub

Private Sub Form_Unload(Cancel As Integer)
          On Error GoTo kdjskdjsk
          
          If tabela.Recordset.RecordCount > 0 Then
             tabela.Recordset.Update
             tabela.Recordset.MoveLast
          End If
             
          
          
          Exit Sub
kdjskdjsk:
          MsgBox Err.Description
          Resume Next
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF10 Then
              Command2_Click
            ElseIf KeyCode = vbKeyF9 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub
