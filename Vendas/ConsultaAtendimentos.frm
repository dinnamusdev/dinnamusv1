VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaAtendimento 
   BackColor       =   &H00D7EBF0&
   Caption         =   "Consulta de Atendimentos"
   ClientHeight    =   5490
   ClientLeft      =   735
   ClientTop       =   3465
   ClientWidth     =   11355
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   11355
   Begin MSDataGridLib.DataGrid TDBGrid1 
      Bindings        =   "ConsultaAtendimentos.frx":0000
      Height          =   3300
      Left            =   195
      TabIndex        =   17
      Top             =   915
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   5821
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "Codigo"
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
         DataField       =   "nomeatendente"
         Caption         =   "Atendente"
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
         DataField       =   "dataentrada"
         Caption         =   "Dt.Entrada"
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
         DataField       =   "horaentrada"
         Caption         =   "Hr.Entrada"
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
         DataField       =   "nomecliente"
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
      BeginProperty Column05 
         DataField       =   "situacao"
         Caption         =   "Situacao"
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
         DataField       =   "conclusao"
         Caption         =   "Conclusao"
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
         DataField       =   "Retirada"
         Caption         =   "Retirada"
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
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column01 
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2204,788
         EndProperty
         BeginProperty Column05 
         EndProperty
         BeginProperty Column06 
         EndProperty
         BeginProperty Column07 
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame3 
      Caption         =   "Situação da OS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   210
      TabIndex        =   9
      Top             =   180
      Width           =   3330
      Begin VB.ComboBox cbSituacaoOS 
         Height          =   315
         ItemData        =   "ConsultaAtendimentos.frx":0014
         Left            =   1140
         List            =   "ConsultaAtendimentos.frx":0027
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   255
         Width           =   2070
      End
      Begin VB.Label Label4 
         Caption         =   "Situação"
         Height          =   195
         Left            =   150
         TabIndex        =   10
         Top             =   315
         Width           =   1005
      End
   End
   Begin MSAdodcLib.Adodc atend 
      Height          =   345
      Left            =   6090
      Top             =   4380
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from atendimento where codigo=null"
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
   Begin VB.CommandButton Command2 
      Caption         =   "&Consultar - <Esc>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   7530
      Picture         =   "ConsultaAtendimentos.frx":0060
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4395
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Consulta de Atendimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1140
      Left            =   135
      TabIndex        =   1
      Top             =   4305
      Width           =   7140
      Begin VB.TextBox txtObjeto 
         Height          =   330
         Left            =   1125
         TabIndex        =   16
         Top             =   750
         Width           =   5880
      End
      Begin VB.TextBox cliente 
         Height          =   330
         Left            =   2805
         TabIndex        =   5
         Top             =   345
         Width           =   4215
      End
      Begin VB.TextBox atendimento 
         Height          =   330
         Left            =   600
         TabIndex        =   2
         Top             =   330
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Objeto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   165
         TabIndex        =   15
         Top             =   765
         Width           =   855
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1905
         TabIndex        =   4
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Nro."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   150
         TabIndex        =   3
         Top             =   360
         Width           =   435
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - <Esc>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   9405
      Picture         =   "ConsultaAtendimentos.frx":04A2
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4365
      Width           =   1695
   End
   Begin VB.TextBox Situacao 
      Height          =   330
      Left            =   2010
      TabIndex        =   7
      Top             =   1980
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Quanto a Data de Entrega"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   3570
      TabIndex        =   8
      Top             =   180
      Width           =   3810
      Begin VB.OptionButton opTodas 
         Caption         =   "&Todas"
         Height          =   210
         Left            =   2475
         TabIndex        =   14
         Top             =   330
         Width           =   1080
      End
      Begin VB.OptionButton opAtrasadas 
         Caption         =   "&Atrasadas"
         Height          =   210
         Left            =   1230
         TabIndex        =   13
         Top             =   330
         Width           =   1410
      End
      Begin VB.OptionButton opNoPrazo 
         Caption         =   "No &Prazo"
         Height          =   210
         Left            =   105
         TabIndex        =   12
         Top             =   345
         Value           =   -1  'True
         Width           =   1410
      End
   End
End
Attribute VB_Name = "ConsultaAtendimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub database_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 27 Then
   Unload Me
End If
If KeyAscii = 13 Then
   atend.RecordSource = "select * from atendimento where PREVISAOENTREGA='" & Format(Database, "m/d/yy") & "' AND SITUACAO='Execução'"
   atend.Refresh
   With atend.Recordset
        If .RecordCount > 0 Then
           .MoveLast
           totalprevistos = .RecordCount
        End If
    End With
    DataGrid1.SetFocus
End If

Exit Sub

dkjfdkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub atendimento_KeyPress(KeyAscii As Integer)
On Error GoTo DFKJFDKJ


If KeyAscii = 13 Then
   If Len(Trim(atendimento)) > 0 Then
      atend.RecordSource = "select * from atendimento where codigo=" & Val(atendimento)
      atend.Refresh
      If atend.Recordset.RecordCount = 0 Then
         MsgBox "Atendimento não cadastrado", vbInformation, "Atendimento"
         atendimento = ""
      Else
         Command2.SetFocus
      End If
   Else
      cliente.SetFocus
   End If
End If

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next

End Sub

Private Sub cbSituacaoOS_Click()
On Error GoTo jfkdjfk
Dim cQueryPrazo As String
If opAtrasadas.Value = True Then
   cQueryPrazo = " and previsaoentrega  < '" & Format(date, "mm/dd/yy") & "'"
ElseIf opNoPrazo.Value = True Then
       cQueryPrazo = " and previsaoentrega  >= '" & Format(date, "mm/dd/yy") & "'"
End If
If cbSituacaoOS = "<<TODAS>>" Then
    atend.RecordSource = "SELECT * FROM ATENDIMENTO WHERE 1=1 " & cQueryPrazo & " order by codigo"
Else
    If cbSituacaoOS = "CONCLUSÃO" Then
       If opAtrasadas.Value = True Then
          cQueryPrazo = " and conclusao > previsaoentrega "
       Else
          cQueryPrazo = " and conclusao <= previsaoentrega "
       End If
    ElseIf cbSituacaoOS = "ENTREGA" Then
           If opAtrasadas.Value = True Then
               cQueryPrazo = " and RETIRADA > previsaoentrega "
           Else
               cQueryPrazo = " and RETIRADA <= previsaoentrega "
           End If
    End If
    atend.RecordSource = "SELECT * FROM ATENDIMENTO WHERE situacao='" & Trim(cbSituacaoOS) & "'" & cQueryPrazo & " order by codigo"
End If
atend.Refresh

 
Exit Sub
jfkdjfk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub cbSituacaoOS_KeyUp(KeyCode As Integer, Shift As Integer)
cbSituacaoOS_Click
End Sub

Private Sub cliente_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DFKJFDKJ

If KeyCode >= 32 Then
      atend.RecordSource = "select * from atendimento where nomecliente like '" & cliente & "%' and situacao='" & Trim(Situacao) & "'order by nomecliente"
      atend.Refresh
End If


 
If KeyCode = 13 Then
    Command2.SetFocus
End If

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Combo1_Change()
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
            On Error GoTo SKJSDKJSD
            If atend.Recordset.AbsolutePosition > 0 Then
                AtendimentoServicos.datPrimaryRs.RecordSource = "SELECT * FROM ATENDIMENTO WHERE CODIGO=" & atend.Recordset!Codigo
                AtendimentoServicos.datPrimaryRs.Refresh
                AtendimentoServicos.txtStatus = Trim(AtendimentoServicos.datPrimaryRs.Recordset!Situacao)
                AtendimentoServicos.BloqueaDesbloqueaTudo True
                Unload Me
            End If
            
            Exit Sub
SKJSDKJSD:
            MsgBox Err.Description
            Resume Next
            
End Sub


Private Sub Form_Activate()
atendimento.SetFocus
ConsultaAtendimento.Caption = "Consulta de Atendimentos - << " & Situacao & " >>"
  End Sub

Private Sub opAtrasadas_Click()
cbSituacaoOS_Click
End Sub

Private Sub opAtrasadas_GotFocus()
cbSituacaoOS_Click
End Sub

Private Sub opNoPrazo_Click()
cbSituacaoOS_Click
End Sub

Private Sub opNoPrazo_GotFocus()
cbSituacaoOS_Click
End Sub

Private Sub opTodas_Click()
cbSituacaoOS_Click
End Sub

Private Sub opTodas_GotFocus()
cbSituacaoOS_Click
End Sub


 
Private Sub txtObjeto_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdkjskdj

If KeyCode >= 32 Then
      atend.RecordSource = "select * from atendimento where codigo in ( select distinct atendimento.codigo from atendimento inner join itensparaservico on atendimento.codigo=itensparaservico.codigo where itensparaservico.nomeitem like '%" & txtObjeto & "%') order by nomecliente"
      atend.Refresh
End If

If KeyCode = 13 Then
    Command2.SetFocus
End If


Exit Sub
sdkjskdj:
MsgBox Err.Description
Resume Next
End Sub
