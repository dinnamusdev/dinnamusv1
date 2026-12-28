VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsAreceber 
   BackColor       =   &H00404040&
   Caption         =   "Baixas do Titulo"
   ClientHeight    =   4725
   ClientLeft      =   1980
   ClientTop       =   450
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
   Icon            =   "ConsAreceber.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4725
   ScaleWidth      =   9510
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ConsAreceber.frx":1E5A
      Height          =   2175
      Left            =   105
      TabIndex        =   17
      Top             =   960
      Width           =   9300
      _ExtentX        =   16404
      _ExtentY        =   3836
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
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "datapagamento"
         Caption         =   "Data do Pagamento"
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
            Format          =   "0.00"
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
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "valorcomjuros"
         Caption         =   "Valor c/ Juros"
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
      BeginProperty Column04 
         DataField       =   "valorpago"
         Caption         =   "Valor Pago"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1814,74
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1604,976
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1755,213
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1725,165
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc tabela 
      Height          =   330
      Left            =   7740
      Top             =   1905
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
      RecordSource    =   "select * from baixarec where codigo=null"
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
   Begin VB.CommandButton Command1 
      Caption         =   "&Cancelar Baixa - F9"
      Enabled         =   0   'False
      Height          =   990
      Left            =   2160
      Picture         =   "ConsAreceber.frx":1E6F
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   3397
      Width           =   1905
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H000000FF&
      ForeColor       =   &H80000005&
      Height          =   315
      Left            =   960
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   525
      Width           =   2055
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00404040&
      Caption         =   "Situação do Titulo"
      ForeColor       =   &H00FFFFFF&
      Height          =   1395
      Left            =   5280
      TabIndex        =   7
      Top             =   3195
      Width           =   4125
      Begin MSMask.MaskEdBox totalpago 
         Height          =   315
         Left            =   2430
         TabIndex        =   10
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
         TabIndex        =   11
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
         TabIndex        =   14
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
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Data do Pagto. Restante"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   225
         TabIndex        =   15
         Top             =   975
         Width           =   2595
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor(es) a Pagar"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   165
         TabIndex        =   9
         Top             =   675
         Width           =   2220
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor(es) Pago(s)"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   195
         TabIndex        =   8
         Top             =   345
         Width           =   2205
      End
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
      Left            =   7920
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   120
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Pagamentos - F10"
      Enabled         =   0   'False
      Height          =   990
      Left            =   105
      Picture         =   "ConsAreceber.frx":3486
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3397
      Width           =   1905
   End
   Begin VB.TextBox digito 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2445
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   180
      Width           =   570
   End
   Begin VB.TextBox titulo 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   960
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   180
      Width           =   1455
   End
   Begin VB.TextBox cliente 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   4020
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   525
      Width           =   5385
   End
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   330
      Left            =   1920
      Top             =   1680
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
      RecordSource    =   "select * from baixarec where codigo=null"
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
   Begin MSAdodcLib.Adodc adoEstorno 
      Height          =   330
      Left            =   3480
      Top             =   2640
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
      RecordSource    =   "select * from baixarec where codigo=null"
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
      Left            =   105
      TabIndex        =   13
      Top             =   555
      Width           =   735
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
      Left            =   105
      TabIndex        =   2
      Top             =   195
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
      Left            =   3240
      TabIndex        =   0
      Top             =   570
      Width           =   630
   End
End
Attribute VB_Name = "ConsAreceber"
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
On Error GoTo EKERKJRK
          
    If tabela.Recordset.AbsolutePosition <= 0 Then
       Exit Sub
    End If
            
    If MsgBox("Confirma o cancelamento da BAIXA SELECIONADA ?", vbYesNo, "Contas a Receber") = vbYes Then
        nValorPago = tabela.Recordset!valorpago
        dDataPago = tabela.Recordset!datapagamento
        
        Estorna_Parcelas ctareceber.datPrimaryrs.Recordset!titulo
        
        PagamentoRec.data5.RecordSource = "select * from caixa where codigo=" & Val(tabela.Recordset!codigocaixa)
        PagamentoRec.data5.Refresh
        tabela.Recordset.Delete
        
        If PagamentoRec.data5.Recordset.RecordCount > 0 Then
            PagamentoRec.data5.Recordset.MoveFirst
            PagamentoRec.data5.Recordset.Delete
        End If
        
        If tabela.Recordset.RecordCount = 0 Then
            ctareceber.datPrimaryrs.Recordset!situacao = " "
            ctareceber.datPrimaryrs.Recordset!valorrestante = ctareceber.datPrimaryrs.Recordset!valor
        Else
            DataRestoPG.Show 1
            ctareceber.datPrimaryrs.Recordset!situacao = "A"
            ctareceber.datPrimaryrs.Recordset!valorrestante = ctareceber.datPrimaryrs.Recordset!valorrestante + nValorPago
            ctareceber.datPrimaryrs.Recordset!dataresto = DataRestoPG.datarp
            Unload DataRestoPG
        End If
        ctareceber.datPrimaryrs.Recordset.Update
        
        Unload Me
    
    End If

Exit Sub

Exit Sub
EKERKJRK:
MsgBox Err.Description
End Sub

Private Sub Estorna_Parcelas(vParvela As String)
On Error GoTo eorirk
Dim CodigoOrc As String
Dim vCodigoPrestacao As String

     If Len(vParvela) > 0 Then
        adoConsulta.RecordSource = "SELECT * FROM dadosorc WHERE codigocotacao=" & Val(vParvela) & " and loja=" & Form1.lojaAtual.Recordset!codigo
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount <= 0 Then
            Exit Sub
        End If
        
        With adoConsulta.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                     vCodigoPrestacao = !codigo
                     adoEstorno.RecordSource = "select codigoorc,LOJA from CAIXA where codigoorc='" & vCodigoPrestacao & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                     adoEstorno.Refresh
                     With adoEstorno.Recordset
                          If .RecordCount > 0 Then
                             .MoveFirst
                             While Not .EOF
                                 .Delete
                                 .MoveNext
                             Wend
                          End If
                     End With
                     .Delete
                     .MoveNext
                Wend
                
                adoEstorno.RecordSource = "select numero,LOJA from cheques where numero='" & vParvela & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
                adoEstorno.Refresh
                With adoEstorno.Recordset
                     If .RecordCount > 0 Then
                        .MoveFirst
                        While Not .EOF
                            .Delete
                            .MoveNext
                        Wend
                     End If
                End With
          
                adoEstorno.RecordSource = "select DOC,LOJA FROM VENDASCARTAO WHERE DOC='" & vParvela & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
                adoEstorno.Refresh
                With adoEstorno.Recordset
                     If .RecordCount > 0 Then
                        .MoveFirst
                        While Not .EOF
                            .Delete
                            .MoveNext
                        Wend
                     End If
                End With
                
             End If
        End With
    Else
        MsgBox "Informação digitada não foi encontrada", vbInformation
    End If

Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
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
            PagamentoRec.Show 1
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

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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
            If IsNull(ctareceber.datPrimaryrs.Recordset!valorrestante) Then
               totalapagar = 0
            Else
               totalapagar = ctareceber.datPrimaryrs.Recordset!valorrestante
            End If
            cSituacaoTitulo = ctareceber.datPrimaryrs.Recordset!situacao
            If cSituacaoTitulo = "Q" Then
               Text1 = "Quitado"
               Label6.Visible = False
               dataresto.Visible = False
            ElseIf cSituacaoTitulo = "A" Then
               Text1 = "AMORTIZADO"
               dataresto = ctareceber.datPrimaryrs.Recordset!dataresto
               Label6.Visible = True
               dataresto.Visible = True
            Else
               Text1 = "EM ABERTO"
               Label6.Visible = False
               dataresto.Visible = False
            End If
            
            cliente = ctareceber.dbcombo1
            titulo = ctareceber.txtFields(0)
            digito = ctareceber.txtFields(1)
            nCodigoLan = Val(ctareceber.txtFields(3))
            tabela.RecordSource = "select * from baixarec where CODIGO=" & nCodigoLan
            tabela.Refresh
            totalpago = 0
            With tabela.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          If Not IsNull(!valorpago) Then
                             totalpago = NTOTALPAGO + !valorpago
                          End If
                          .MoveNext
                    Wend
                    .MoveFirst
                 End If
                 
            End With
            dbgrid1.SetFocus
Exit Sub
erroactive:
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
