VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form RelComissao 
   Caption         =   "Relatorio de Comissões de Venda"
   ClientHeight    =   7755
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11610
   LinkTopic       =   "Form7"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7755
   ScaleWidth      =   11610
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSDataListLib.DataCombo DbCombo1 
      Bindings        =   "comissao.frx":0000
      Height          =   315
      Left            =   1080
      TabIndex        =   14
      Top             =   585
      Width           =   3165
      _ExtentX        =   5583
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "comissao.frx":0017
      Height          =   4110
      Left            =   60
      TabIndex        =   13
      Top             =   1410
      Width           =   11460
      _ExtentX        =   20214
      _ExtentY        =   7250
      _Version        =   393216
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "VENDEDOR"
         Caption         =   "VENDEDOR"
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
         DataField       =   "VALORVISTA"
         Caption         =   "Vendas."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "comissaoav"
         Caption         =   "Comissão"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "totalcomissao"
         Caption         =   "Total de Comissão"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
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
            ColumnWidth     =   6570,142
         EndProperty
         BeginProperty Column01 
            Alignment       =   1
            ColumnWidth     =   1230,236
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnWidth     =   1275,024
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
            ColumnWidth     =   1649,764
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   330
      Left            =   9240
      Top             =   360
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
      RecordSource    =   "select * from dadosorc where codigo=null"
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
   Begin VB.PictureBox CrystalReport1 
      Height          =   480
      Left            =   9135
      ScaleHeight     =   420
      ScaleWidth      =   1140
      TabIndex        =   12
      Top             =   4320
      Width           =   1200
   End
   Begin VB.Frame Frame2 
      Height          =   45
      Left            =   -30
      TabIndex        =   11
      Top             =   1110
      Width           =   11820
   End
   Begin VB.Frame Frame1 
      Height          =   45
      Left            =   240
      TabIndex        =   9
      Top             =   6540
      Width           =   11265
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   360
      Left            =   330
      TabIndex        =   8
      Top             =   5865
      Width           =   8310
      _ExtentX        =   14658
      _ExtentY        =   635
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Consultar"
      Height          =   930
      Left            =   4590
      Picture         =   "comissao.frx":002E
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   45
      Width           =   1950
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   930
      Left            =   6900
      Picture         =   "comissao.frx":0470
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   6720
      Width           =   1950
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Imprime"
      Height          =   930
      Left            =   3345
      Picture         =   "comissao.frx":08B2
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   6765
      Width           =   1950
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   270
      Left            =   1005
      TabIndex        =   1
      Top             =   165
      Width           =   1380
      _ExtentX        =   2434
      _ExtentY        =   476
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   270
      Left            =   2880
      TabIndex        =   2
      Top             =   195
      Width           =   1380
      _ExtentX        =   2434
      _ExtentY        =   476
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox totalger 
      Height          =   405
      Left            =   8700
      TabIndex        =   10
      Top             =   5940
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   714
      _Version        =   393216
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc empresa 
      Height          =   330
      Left            =   7560
      Top             =   480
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
      RecordSource    =   "select * from lojas"
      Caption         =   "empresa"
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
   Begin MSAdodcLib.Adodc paramrel 
      Height          =   330
      Left            =   9795
      Top             =   360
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
      RecordSource    =   "select * from parrelatorios where codigo=null"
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
   Begin MSAdodcLib.Adodc comissao 
      Height          =   330
      Left            =   8520
      Top             =   360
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
      RecordSource    =   "select * from comissao"
      Caption         =   "empresa"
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
   Begin MSAdodcLib.Adodc itensorc 
      Height          =   330
      Left            =   8580
      Top             =   195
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
      RecordSource    =   "select * from itensorc where codigo = null"
      Caption         =   "empresa"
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
   Begin MSAdodcLib.Adodc vendedor 
      Height          =   330
      Left            =   8460
      Top             =   555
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
      RecordSource    =   "select * from vendedor "
      Caption         =   "empresa"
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
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H80000007&
      Caption         =   "Total Geral"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   315
      Left            =   8700
      TabIndex        =   15
      Top             =   5655
      Width           =   2685
   End
   Begin VB.Label Label3 
      Caption         =   "Vendedor"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   630
      Width           =   765
   End
   Begin VB.Label Label2 
      Caption         =   "Ate"
      Height          =   300
      Left            =   2475
      TabIndex        =   3
      Top             =   195
      Width           =   390
   End
   Begin VB.Label Label1 
      Caption         =   "De"
      Height          =   300
      Left            =   675
      TabIndex        =   0
      Top             =   195
      Width           =   1410
   End
End
Attribute VB_Name = "RelComissao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
        Unload Me
End Sub

Private Sub Command2_Click()

Exit Sub
With Data1.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                    .Delete
                    .MoveNext
               Wend
               .AddNew
               Data1.UpdateRecord
               .MoveLast
               .Edit
               !Data1 = DataI
               !Data2 = DataF
               Data1.UpdateRecord
            End If
   End With
         
 
 '  CrystalReport1.RetrieveDataFiles
   '          CrystalReport1.Action = 1
End Sub

Private Sub Command3_Click()
On Error GoTo kjfdkjdfkj
            With comissao.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                         .Delete
                         .MoveNext
                    Wend
                 End If
            End With
            
            If Trim(dbcombo1) = "TODOS" Then
               dadosorc.RecordSource = "SELECT * FROM DADOSORC WHERE data>='" & DataI & "' AND data<='" & DataF & "' and recebido='S' and loja=" & Form1.lojaAtual.Recordset!codigo
            Else
               dadosorc.RecordSource = "SELECT * FROM DADOSORC WHERE data>='" & DataI & "' AND data<='" & DataF & "' AND VENDEDOR='" & dbcombo1 & "' and recebido='S' and loja=" & Form1.lojaAtual.Recordset!codigo
            End If
            'totalger = 0
            'totalav = 0
            'totalap = 0
            nTotalav = 0
            nTotalAp = 0
            nTotalGer = 0
            
            
            dadosorc.Refresh
            With dadosorc.Recordset
                 If .RecordCount > 0 Then
                    
                   
                    
                    nPercComAv = Form1.lojaAtual.Recordset!comissaoav
                    nPercComAp = Form1.lojaAtual.Recordset!comissaoap
                    
                    .MoveLast
                    ProgressBar1.Max = .RecordCount
                    ProgressBar1.Value = 0
                    
                    .MoveFirst
                    While Not .EOF
                            
                           If comissao.Recordset.RecordCount > 0 Then
                           comissao.Recordset.MoveFirst
                           comissao.Recordset.Find ("vendedor='" & !vendedor & "'")
                           End If
                           If comissao.Recordset.EOF Then
                              comissao.Recordset.AddNew
                           
                              comissao.Recordset!vendedor = !vendedor
                              comissao.Recordset!valorvista = 0
                              comissao.Recordset!vendaprazo = 0
                              comissao.Recordset.Update
                              ntotalavista = 0
                              nTotalAprazo = 0
                           Else
                              ntotalavista = comissao.Recordset!valorvista
                              nTotalAprazo = comissao.Recordset!vendaprazo
                           End If
                           itensorc.RecordSource = "select * from itensorc where codigo='" & !codigo & "'"
                           itensorc.Refresh
                           With itensorc.Recordset
                                If .RecordCount > 0 Then
                                   .MoveFirst
                                   While Not .EOF
                                         
                                            ntotalavista = ntotalavista + !total
                                            nTotalav = nTotalav + !total
                                         
                                         .MoveNext
                                   Wend
                                End If
                           End With
                           
                           
                           comissao.Recordset!valorvista = ntotalavista
                           comissao.Recordset!vendaprazo = nTotalAprazo
                           comissao.Recordset!comissaoav = (nPercComAv * ntotalavista) / 100
                           comissao.Recordset!comissaoap = (nPercComAp * nTotalAprazo) / 100
                           comissao.Recordset!totalcomissao = (nPercComAv * ntotalavista) / 100 + (nPercComAp * nTotalAprazo) / 100
                           comissao.Recordset!TOTALVENDA = ntotalavista + nTotalAprazo
                           
                           comissao.Recordset.Update
                           ProgressBar1.Value = ProgressBar1.Value + 1
                          .MoveNext
                       
                    Wend
                    totalav = nTotalav
                    totalap = nTotalAp
                    totalger = nTotalav + nTotalAp

                 Else
                    MsgBox "Não existem vendas para o dados especificados", vbCritical, "Comissão"
                    Exit Sub
                 End If
            End With
            Exit Sub
kjfdkjdfkj:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub dataf_GotFocus()
            DataF.Mask = "99/99/99"
            DataF.SelLength = Len(DataF.Mask)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               dbcombo1.SetFocus
            End If
End Sub

Private Sub dataf_LostFocus()
            If IsDate(DataF) = False Then
               MsgBox "Data invalida", vbCritical, "Comissão"
               DataF.SetFocus
            Else
               DataF.Mask = ""
            End If
End Sub

Private Sub datai_GotFocus()
            DataI.Mask = "99/99/99"
            DataI.SelLength = Len(DataI.Mask)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               DataF.SetFocus
               
            End If
End Sub

Private Sub datai_LostFocus()
            If IsDate(DataI) = False Then
               DataI.SetFocus
               MsgBox "Data invalida", vbCritical, "Comissão"
               
            Else
               DataI.Mask = ""
            End If
            
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
            If Len(Trim(dbcombo1)) = 0 Then
               dbcombo1 = "TODOS"
            End If
            Command3.SetFocus
            End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

On Error GoTo sdldfkd
        vendedor.RecordSource = "select * from vendedor where loja=" & Form1.lojaAtual.Recordset!codigo
        vendedor.Refresh
        DataI = Date
        DataF = Date
        With comissao.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                     .Delete
                     .MoveNext
                Wend
             End If
        End With
        Exit Sub
sdldfkd:
        MsgBox Err.Description
End Sub

