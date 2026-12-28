VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form compdep 
   Caption         =   "Controle de Cheques"
   ClientHeight    =   7065
   ClientLeft      =   1095
   ClientTop       =   4020
   ClientWidth     =   10095
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   10095
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSDataListLib.DataCombo dcComboContas 
      Bindings        =   "compdepch.frx":0000
      Height          =   330
      Left            =   285
      TabIndex        =   9
      Top             =   1965
      Visible         =   0   'False
      Width           =   7620
      _ExtentX        =   13441
      _ExtentY        =   582
      _Version        =   393216
      Style           =   2
      ListField       =   "Titular"
      BoundColumn     =   "ContaCorrente"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc adoContasCorrente 
      Height          =   330
      Left            =   7740
      Top             =   315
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"compdepch.frx":0020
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
   Begin VB.TextBox envelope 
      Height          =   345
      Left            =   1005
      TabIndex        =   0
      Top             =   180
      Width           =   1350
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   345
      Left            =   1020
      TabIndex        =   1
      Top             =   600
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   609
      _Version        =   393216
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox nTotalCheques 
      Height          =   360
      Left            =   8280
      TabIndex        =   16
      Top             =   6540
      Width           =   1425
      _ExtentX        =   2514
      _ExtentY        =   635
      _Version        =   393216
      BackColor       =   12648447
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   8280
      TabIndex        =   15
      Top             =   6195
      Width           =   1425
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   780
      Left            =   4185
      Picture         =   "compdepch.frx":02A7
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   6195
      Width           =   1545
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Processar Lote"
      Height          =   780
      Left            =   2550
      Picture         =   "compdepch.frx":06E9
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6210
      Width           =   1545
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "compdepch.frx":0B2B
      Height          =   315
      Left            =   1020
      TabIndex        =   4
      Top             =   1035
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "ContaCorrente"
      BoundColumn     =   "Titular"
      Text            =   ""
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "compdepch.frx":0B4B
      Height          =   4665
      Left            =   15
      TabIndex        =   6
      Top             =   1485
      Width           =   10050
      _ExtentX        =   17727
      _ExtentY        =   8229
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
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "numerocheque"
         Caption         =   "No.Cheque"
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
         DataField       =   "data"
         Caption         =   "Data"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "R$ ##,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "cliente"
         Caption         =   "Cliente"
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
      BeginProperty Column05 
         DataField       =   "envelope"
         Caption         =   "Envelope"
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
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column04 
            Button          =   -1  'True
         EndProperty
         BeginProperty Column05 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc HISTORICO 
      Height          =   435
      Left            =   3600
      Top             =   2415
      Visible         =   0   'False
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   767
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from MoviSituCh where chaveunica=null"
      Caption         =   "Adodc2"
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
   Begin MSMask.MaskEdBox dataf 
      Height          =   345
      Left            =   3045
      TabIndex        =   2
      Top             =   585
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   609
      _Version        =   393216
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc cadcheques 
      Height          =   435
      Left            =   1515
      Top             =   1575
      Visible         =   0   'False
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   767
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cheques WHERE CHAVEID=NULL"
      Caption         =   "Adodc2"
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
   Begin MSMask.MaskEdBox dtmov 
      Height          =   345
      Left            =   5430
      TabIndex        =   3
      Top             =   555
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   609
      _Version        =   393216
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3105
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   3330
      Width           =   1110
   End
   Begin MSAdodcLib.Adodc chcp 
      Height          =   375
      Left            =   810
      Top             =   2355
      Visible         =   0   'False
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   661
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from compdepch WHERE CHAVEUNICA=NULL"
      Caption         =   "Adodc2"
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
   Begin MSDataListLib.DataCombo cbDetalhesConta 
      Bindings        =   "compdepch.frx":0B5E
      Height          =   330
      Left            =   2145
      TabIndex        =   5
      Top             =   1035
      Width           =   7560
      _ExtentX        =   13335
      _ExtentY        =   582
      _Version        =   393216
      ListField       =   "Titular"
      BoundColumn     =   "ContaCorrente"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Envelope"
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
      Left            =   150
      TabIndex        =   21
      Top             =   210
      Width           =   930
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Depositar"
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
      Left            =   4530
      TabIndex        =   20
      Top             =   630
      Width           =   1020
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Para Remover o cheque da relação click duas vezes sobre ele"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   645
      Left            =   165
      TabIndex        =   19
      Top             =   6300
      Width           =   2145
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Até"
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
      Left            =   2490
      TabIndex        =   18
      Top             =   630
      Width           =   930
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Do Dia"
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
      Left            =   165
      TabIndex        =   17
      Top             =   630
      Width           =   930
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Valor dos Cheques :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   345
      Left            =   6135
      TabIndex        =   14
      Top             =   6600
      Width           =   2160
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Cheques :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   345
      Left            =   6195
      TabIndex        =   13
      Top             =   6240
      Width           =   1995
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   915
      Left            =   6030
      Top             =   6165
      Width           =   8925
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   945
      Left            =   -1080
      Top             =   6165
      Width           =   8025
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Na Conta"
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
      Height          =   300
      Left            =   90
      TabIndex        =   12
      Top             =   1065
      Width           =   2775
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   1530
      Left            =   -150
      Top             =   -15
      Width           =   11190
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Lote de Lançamento nr."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   300
      Left            =   900
      TabIndex        =   10
      Top             =   3360
      Width           =   2775
   End
End
Attribute VB_Name = "compdep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
  
Private Sub cbDetalhesConta_Change()
        DataCombo1 = cbDetalhesConta.BoundText
End Sub

Private Sub cbDetalhesConta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"


End Sub

Private Sub cbDetalhesConta_LostFocus()
 If Not IsDate(datai) Or Not IsDate(dataf) Or Not IsDate(dtmov) Then Exit Sub
       
      CarregaCheques
      DataGrid1.SetFocus
End Sub

Private Sub Command1_Click()
On Error GoTo eoror
                With chcp.Recordset
                     If .RecordCount > 0 Then
                        .MoveFirst
                        ntotalch = 0
                        While Not .EOF
                            ntotalch = ntotalch + !valor
                            .MoveNext
                        Wend
                        Text2 = .RecordCount
                        nTotalCheques = ntotalch
                        .MoveFirst
                     End If
                End With

                If MsgBox("Confirma o processamento do Lote # " & Text1 & " # ?", vbYesNo) = vbYes Then
                   cadcheques.Refresh
                   historico.Refresh
                   With cadcheques.Recordset
                        While Not chcp.Recordset.EOF
                              nCheque = chcp.Recordset!idch
                              .MoveFirst
                              .Find ("chaveid=" & nCheque)
                              If Not .EOF Then
                                      With historico.Recordset
                                                .AddNew
                                                !chaveunica = GerarNovoCodigoTabela(historico.ConnectionString, "movisituch")
                                                !Num = cadcheques.Recordset!chaveid
                                                If compdep.Caption = "Compensar Cheques" Then
                                                   !codsituacao1 = "99"
                                                   !nomesituacao = "Compensado"
                                                Else
                                                   !codsituacao1 = "1"
                                                   !nomesituacao = "Depositado"
                                                End If
                                                   'Cadastrocheques.cheques.Recordset!depositar = chcp.Recordset!Data
                                                   cadcheques.Recordset!CONTADEPOSITO = chcp.Recordset!conta
                                                   If compdep.Caption = "Depositar Cheques" Then
                                                      cadcheques.Recordset!CODSITUACAO = "1"
                                                      cadcheques.Recordset!situacao = "DEPOSITADO"
                                                      
                                                   Else
                                                      cadcheques.Recordset!CODSITUACAO = "99"
                                                      cadcheques.Recordset!situacao = "COMPENSADO"
                                                   End If
                                                   cadcheques.Recordset!envelope = chcp.Recordset!envelope
                                                   cadcheques.Recordset!DATAMOV = dtmov
                                                   
                                                   cadcheques.Recordset.Update
                                                   
                                                
                                                !Data = dtmov
                                                !cliente = chcp.Recordset!cliente
                                                !valor = chcp.Recordset!valor
                                                .Update
                                                
                                                
                                 End With
                                 
                                 chcp.Recordset.MoveNext
                              End If
                        Wend
                   End With
                End If
                
                chcp.RecordSource = "select * from compdepch where 1>1"
                chcp.Refresh
                Exit Sub
                
eoror:
                MsgBox Err.Description
                Resume Next
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub DataCombo1_Change()
cbDetalhesConta = DataCombo1.BoundText
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    DataGrid1.SetFocus
End If
End Sub

Private Sub DataCombo1_LostFocus()
      
      If Not IsDate(datai) Or Not IsDate(dataf) Or Not IsDate(dtmov) Then Exit Sub
       
      CarregaCheques
      DataGrid1.SetFocus
     
     
End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(dataf) Then
      MsgBox "Data invalida"
   Else
      dtmov.SetFocus
    End If
End If
End Sub
Private Sub CarregaCheques()
On Error GoTo ksksjkd
               With chcp.Recordset
                    If .RecordCount > 0 Then
                        .MoveFirst
                        While Not .EOF
                                  .Delete
                                  .MoveNext
                        Wend
                    End If
               End With
               If compdep.Caption = "Compensar Cheques" Then
                  cadcheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 and datamov>='" & Format(datai, "mm/dd/yy") & "' and datamov <='" & Format(dataf, "mm/dd/yy") & "' and codsituacao='1' and loja=" & Form1.lojaAtual.Recordset!codigo
               Else
                  cadcheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 and codsituacao='0' and ( datamov>='" & Format(datai, "mm/dd/yy") & "' and datamov<='" & Format(dataf, "mm/dd/yy") & "') and loja=" & Form1.lojaAtual.Recordset!codigo  ' and codsituacao <>'99' and codsituacao <>'92'"
               End If
              
               cadcheques.Refresh
               With cadcheques.Recordset
                    If .RecordCount = 0 Then
                        MsgBox "Não achei os cheques"
                        
                    Else
                        .MoveFirst
                       While Not .EOF
                                 If compdep.Caption = "Compensar Cheques" Then
                                 dDataMov = !DATAMOV
                                 Else
                                 dDataMov = !depositar
                                 End If
                                 nIndUnico = !chaveid
                                 nCodSituacaoAtual = !CODSITUACAO
                                 nValor = !valor
                                 cCliente = !NomeCliente
                                 nNumeroCheque = !numerocheque
                                 
                                 With chcp.Recordset
                                  
                                         .AddNew
                                         !Data = dDataMov
                                         !codlote = Val(Text1)
                                         !valor = IIf(IsNull(nValor), 0, nValor)
                                         !cliente = cCliente
                                         !numerocheque = nNumeroCheque
                                         !idch = nIndUnico
                                         !envelope = envelope
                                         !conta = DataCombo1
                                         .Update
                                  
                                 End With
                                .MoveNext
                       Wend
                    End If
              End With
              
              'TDBGrid1.Columns(1).Alignment = dbgLeft
              '  TDBGrid1.Columns(2).Alignment = dbgRight
              '  TDBGrid1.Columns(3).Alignment = dbgLeft
              Exit Sub
ksksjkd:
              MsgBox Err.Description
              Resume Next
      
End Sub

Private Sub DataGrid1_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo DKFJKJ
If cbDetalhesConta.Enabled Then
    With chcp.Recordset
        If ColIndex = 4 And .AbsolutePosition > 0 Then
             dcComboContas.Top = DataGrid1.RowTop(DataGrid1.Row) + DataGrid1.Top '+ DataGrid1.RowHeight
             dcComboContas.Left = DataGrid1.Columns(0).Left + DataGrid1.Left
             dcComboContas.Visible = True
             dcComboContas.SetFocus
             SendKeys "%{down}" + "{down}"
        End If
    End With
End If
Exit Sub
DKFJKJ:
MsgBox Err.Description
Resume Next

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo eororjk
        If KeyAscii = 13 Then
           If DataGrid1.Col = 0 Then
                nTotal = chcp.Recordset.RecordCount
                nRegistroatual = chcp.Recordset.AbsolutePosition
                With chcp.Recordset
                        .Update
                        .Requery
                        
                        
                        If nTotal = nRegistroatual Then
                           .MoveLast
                        Else
                            Move nRegistroatual - 1, 1
                        End If
                End With
         
              With Cadastrocheques.cheques.Recordset
                    If Cadastrocheques.cheques.Recordset.AbsolutePosition > 0 Then
                    .MoveFirst
                    .Find ("numerocheque='" & chcp.Recordset!numerocheque & "'")
                    If .EOF Then
                        MsgBox "Não achei o cheques"
                        
                    Else
                       
                        nValor = !valor
                        dEmissao = !Emissao
                        cCliente = !NomeCliente
                        dDataDEp = !depositar
                        
                        With chcp.Recordset
                             !Data = Date
                             !valor = nValor
                             !cliente = cCliente
                             !conta = DataCombo1
                             

                        End With
                         SendKeys "{DOWN}"
                    End If
                    End If
              End With
              
              
           End If
        End If
        Exit Sub
eororjk:
        MsgBox Err.Description
        Resume Next
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown And Shift = 4 And DataGrid1.Col = 4 Then
    DataGrid1_ButtonClick 4
End If

End Sub

Private Sub DataGrid1_OnAddNew()
            chcp.Recordset!codlote = Val(Text1)
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(datai) Then
      MsgBox "Data invalida"
   Else
      dataf.SetFocus
   End If

End If

End Sub

Private Sub dcComboContas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dcComboContas_LostFocus

End If


End Sub

Private Sub dcComboContas_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    dcComboContas.BoundText = ""
    dcComboContas.Visible = False
End If
End Sub

Private Sub dcComboContas_LostFocus()
If dcComboContas.BoundText <> "" Then
    DataGrid1.Columns(4).Value = dcComboContas.BoundText
    dcComboContas.Visible = False
End If

End Sub

Private Sub dtmov_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(dtmov) Then
      MsgBox "Data invalida"
   Else
      If compdep.Caption = "Compensar Cheques" Then
         CarregaCheques
      Else
          DataCombo1.SetFocus
      End If

    End If
End If
End Sub

Private Sub envelope_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    datai.SetFocus
End If
End Sub

Private Sub Form_Activate()
On Error GoTo eroror
cadcheques.Refresh
                chcp.RecordSource = "select isnull(MAX(CHAVEUNICA),0) AS EXPR1 FROM compdepch"
                chcp.Refresh
               
                
                chcp.Recordset.MoveFirst
                nCodigo = chcp.Recordset!EXPR1 + 1
                   
                chcp.RecordSource = "select * from compdepch where codlote=" & nCodigo
                chcp.Refresh
                
                   With chcp.Recordset
                     .AddNew
                     !codlote = nCodigo
                     .Update
                     
                     chcp.Refresh
                     Text1 = nCodigo
                     
                     .MoveLast
                     If compdep.Caption = "Depositar Cheques" Then
                        datai.SetFocus
                        
                     Else
                        DataCombo1.Enabled = False
                        cbDetalhesConta.Enabled = False
                        Label8 = "Compensar"
                        datai.SetFocus
                     End If
                     
                     envelope.SetFocus
                    
                End With
                
                Exit Sub
eroror:
                MsgBox Err.Description
End Sub

Private Sub tabela_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
End Sub

Private Sub Text3_Change()

End Sub

Private Sub TDBDropDown1_Click()

End Sub

Private Sub TDBGrid1_DblClick()
  If MsgBox("Deseja remover o cheque da Relação ?", vbYesNo) = vbYes Then
                chcp.Recordset.Delete
                chcp.Refresh
                
            End If
End Sub
