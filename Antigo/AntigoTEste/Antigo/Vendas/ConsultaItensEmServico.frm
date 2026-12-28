VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaItensServicos 
   BorderStyle     =   0  'None
   Caption         =   "ConsultaItens"
   ClientHeight    =   5490
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8265
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   8265
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frameItensAtendimento 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   5460
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8265
      Begin VB.TextBox BuscaItensServ 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   120
         TabIndex        =   2
         Top             =   4995
         Width           =   8025
      End
      Begin VB.CommandButton Command6 
         Caption         =   "X"
         Height          =   240
         Left            =   7845
         TabIndex        =   1
         Top             =   135
         Width           =   285
      End
      Begin MSDataGridLib.DataGrid gradeItensServ 
         Bindings        =   "ConsultaItensEmServico.frx":0000
         Height          =   4620
         Left            =   105
         TabIndex        =   3
         Top             =   360
         Width           =   8040
         _ExtentX        =   14182
         _ExtentY        =   8149
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   -2147483624
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Caption         =   "Itens Disponíveis"
         ColumnCount     =   1
         BeginProperty Column00 
            DataField       =   "descricao"
            Caption         =   "Descrição"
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
               ColumnWidth     =   7350,237
            EndProperty
         EndProperty
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         Caption         =   "Consulta de Itens em Atendimento"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   4
         Top             =   150
         Width           =   8010
      End
   End
End
Attribute VB_Name = "ConsultaItensServicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Private Sub Command6_Click()
Unload Me
End Sub

Private Sub Form_Activate()
On Error GoTo dfkdjkjf
    Set gradeItensServ.DataSource = AtendimentoServicos.TabelaItensServ
    BuscaItensServ.SetFocus
    BuscaItensServ_KeyUp 0, 0
Exit Sub
dfkdjkjf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
    Me.Hide
End If
End Sub

Private Sub gradeItensServ_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   KeyAscii = 0
   BuscaItensServ_KeyPress (13)
   KeyAscii = 0
   
End If
End Sub

Private Sub BuscaItensServ_GotFocus()
On Error GoTo djkdfkjfd
                Me.KeyPreview = False
 
               If Len(BuscaItensServ) > 0 Then
                  
                  AtendimentoServicos.TabelaItensServ.RecordSource = "select * from ItensServicos where descricao like '" & BuscaItensServ & "%'  order by descricao"
                  AtendimentoServicos.TabelaItensServ.Refresh
                  With AtendimentoServicos.TabelaItensServ.Recordset
                       If .RecordCount = 0 Then
                          
                           
                          If MsgBox("Item não cadastrado." & String(2, vbCrLf) & UCase("Deseja incluir no cadastro ?"), vbYesNo + vbInformation, "Atendimento") = vbYes Then
                             naofaz = "S"
                             CadItemServ.CNOME = BuscaItensServ
                             CadItemServ.Show 1
                             
                             
                          End If
                           
                          Exit Sub
                       End If
                  End With
                  
               
               End If
               BuscaItensServ.SetFocus
               SendKeys "{end}"
Exit Sub
djkdfkjfd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BuscaItensServ_KeyPress(KeyAscii As Integer)
On Error GoTo dkdfkjdf

If KeyAscii = 13 Then
   
   If AtendimentoServicos.TabelaItensServ.Recordset.AbsolutePosition > 0 Then
        With AtendimentoServicos.ItensServ.Recordset
        
             !Item = nItemNovo
             !CODITEM = AtendimentoServicos.TabelaItensServ.Recordset!Codigo
             !NOMEITEM = AtendimentoServicos.TabelaItensServ.Recordset!descricao
             !fabricante = AtendimentoServicos.TabelaItensServ.Recordset!fabricante
             !qT = 1
             .Update
        End With
   End If
   KeyAscii = 0
   Me.Hide
   

   
   Exit Sub
   
End If

Exit Sub

dkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BuscaItensServ_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eororj

'If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
'   gradeItensServ.SetFocus
'   Exit Sub
'End If
 
If KeyCode >= 32 Or KeyCode = 0 Then
    If Len(BuscaItensServ) > 0 Then
       AtendimentoServicos.TabelaItensServ.RecordSource = "select * from ItensServicos where descricao like '" & BuscaItensServ & "%'  order by descricao"
       AtendimentoServicos.TabelaItensServ.Refresh
    End If
End If

If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
   If KeyCode = vbKeyUp Then
      SendKeys "{up}"
   Else
      SendKeys "{down}"
   End If
   gradeItensServ.SetFocus
   Exit Sub
End If

If KeyCode = 27 Then
     Me.Hide
     Exit Sub
 End If
 
 Exit Sub
eororj:
 MsgBox Err.Description
 Resume Next

End Sub

Private Sub BuscaItensServ_LostFocus()
Me.KeyPreview = True
End Sub

