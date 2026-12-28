VERSION 5.00
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCHRT20.OCX"
Begin VB.Form frmGrafico 
   Caption         =   "Grafico"
   ClientHeight    =   6360
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9195
   LinkTopic       =   "Form2"
   ScaleHeight     =   6360
   ScaleWidth      =   9195
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraOpcoes 
      Caption         =   "Opções"
      Height          =   855
      Left            =   0
      TabIndex        =   2
      Top             =   120
      Width           =   9150
      Begin VB.ComboBox cbTipoGrafico 
         Height          =   315
         ItemData        =   "frmGrafico.frx":0000
         Left            =   1335
         List            =   "frmGrafico.frx":0011
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   315
         Width           =   2265
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo de Grafico"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame fraGrafico 
      Height          =   5250
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   9150
      Begin MSChart20Lib.MSChart gResultado 
         Height          =   4740
         Left            =   90
         OleObjectBlob   =   "frmGrafico.frx":0031
         TabIndex        =   1
         Top             =   255
         Width           =   8940
      End
   End
End
Attribute VB_Name = "frmGrafico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public rstResultado As ADODB.Recordset
Function UI_AjustarComponentes()
On Error GoTo skdjsk


fraGrafico.Width = Me.Width - 210
gResultado.Width = fraGrafico.Width - 210

fraGrafico.Height = Me.Height - 1515
gResultado.Height = fraGrafico.Height - 360

fraOpcoes.Width = Me.Width - 210
'fraOpcoes.Height = Me.Height - 5910


Exit Function
skdjsk:
MsgBox Err.Description

End Function

Private Sub cbTipoGrafico_Click()
If cbTipoGrafico.ListIndex >= 0 Then
    gResultado.chartType = cbTipoGrafico.ItemData(cbTipoGrafico.ListIndex)
End If
End Sub

Private Sub Form_Activate()
   RenderizarGrafico rstResultado
End Sub

Private Sub Form_Resize()
UI_AjustarComponentes
End Sub


Function RenderizarGrafico(rstTmp As ADODB.Recordset) As Boolean
On Error GoTo skdjskj

With rstTmp
    
    


    If .RecordCount > 0 Then
        gResultado.ColumnCount = .RecordCount
        
        .MoveFirst
        
        gResultado.RowLabel = rstResultado.Fields(0).Name
        While Not .EOF
                   'gResultado.ColumnLabelIndex =
                   gResultado.Column = .AbsolutePosition
                   gResultado.ColumnLabel = TratarNulo(rstResultado(0).Value, "NULO")
                   gResultado.Data = rstResultado(rstResultado.Fields.Count - 1).Value
                   'gResultado.ColumnLabelCount
                  'gResultado.Row = .AbsolutePosition
                  'gResultado.RowLabel = TratarNulo(rstResultado(0).Value, "NULO")
                  'gResultado.Data = rstResultado(rstResultado.Fields.Count - 1).Value
                  
                  
                  .MoveNext
        Wend
        'gResultado.ChartData = X
    End If

End With



RenderizarGrafico = True

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function

