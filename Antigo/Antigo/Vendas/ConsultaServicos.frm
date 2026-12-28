VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaServicos 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Form3"
   ClientHeight    =   5595
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8790
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   ScaleHeight     =   5595
   ScaleWidth      =   8790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox BuscaServ 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   60
      TabIndex        =   2
      Top             =   5070
      Width           =   8640
   End
   Begin MSDataGridLib.DataGrid gradeServicos 
      Bindings        =   "ConsultaServicos.frx":0000
      Height          =   4755
      Left            =   60
      TabIndex        =   0
      Top             =   315
      Width           =   8640
      _ExtentX        =   15240
      _ExtentY        =   8387
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Cod."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "#,###.99"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nome"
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
      BeginProperty Column02 
         DataField       =   "preco"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##.00"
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
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5669,858
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1604,976
         EndProperty
      EndProperty
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Caption         =   "Tabela de Serviços Cadastrados"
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
      Left            =   75
      TabIndex        =   1
      Top             =   105
      Width           =   8610
   End
End
Attribute VB_Name = "ConsultaServicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Activate()
On Error GoTo sdkdjsk

    Set gradeServicos.DataSource = AtendimentoServicos.TabelaServicos
    BuscaServ.SetFocus
    BuscaServ_KeyUp 0, 0


Exit Sub
sdkdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If KeyAscii = 27 Then
   KeyAscii = 0
   Me.Hide
End If
End Sub

Private Sub BuscaServ_GotFocus()
On Error GoTo djkdfkjfd
 
 
               If Len(BuscaServ) > 0 Then
                  
                  AtendimentoServicos.TabelaServicos.RecordSource = "select * from TabelaDeServicos where nome like '" & BuscaServ & "%'  order by nome"
                  AtendimentoServicos.TabelaServicos.Refresh
                  
                  
               

               End If
             
               'BuscaServ.SetFocus
                'SendKeys "{end}"
Exit Sub
djkdfkjfd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BuscaServ_KeyPress(KeyAscii As Integer)
On Error GoTo dkdfkjdf

If KeyAscii = 13 Then
   With AtendimentoServicos.ServRealizados.Recordset
         If AtendimentoServicos.TabelaServicos.Recordset.AbsolutePosition < 0 Then Exit Sub
         
        !CODITEM = AtendimentoServicos.TabelaServicos.Recordset!Codigo
        !NOMEITEM = AtendimentoServicos.TabelaServicos.Recordset!nome
        !Preco = AtendimentoServicos.TabelaServicos.Recordset!Preco
        !Precooriginal = AtendimentoServicos.TabelaServicos.Recordset!Preco
        !Total = AtendimentoServicos.TabelaServicos.Recordset!Preco
        !CUSTO = IIf(IsNull(AtendimentoServicos.TabelaServicos.Recordset!CUSTO), 0, AtendimentoServicos.TabelaServicos.Recordset!CUSTO)
        !qT = 1
        .Update
   End With
   
   AtendimentoServicos.SomaItens (2)
   AtendimentoServicos.SomaTotaisFormas
   Me.Hide
   Exit Sub
End If

Exit Sub

dkdfkjdf:
MsgBox Err.Description
Resume Next

End Sub

Private Sub BuscaServ_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eororj
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               gradeServicos.SetFocus
               
               
               Exit Sub
End If
 
If KeyCode >= 32 Then
               
               If Len(BuscaServ) > 0 Then
                  
                  AtendimentoServicos.TabelaServicos.RecordSource = "select * from TabelaDeServicos where nome like '" & BuscaServ & "%'  order by nome"
                  AtendimentoServicos.TabelaServicos.Refresh
                  
               
               End If
                
               
            End If
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
               gradeServicos.SetFocus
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

Private Sub gradeServicos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  KeyAscii = 0
  BuscaServ_KeyPress (13)
End If
End Sub
