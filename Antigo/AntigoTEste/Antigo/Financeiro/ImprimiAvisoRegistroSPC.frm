VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form ImprimirAvisoRegistroSPC 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Imprime Aviso Registro SPC"
   ClientHeight    =   1680
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1680
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      Caption         =   "Com &Relação dos Fichados"
      Height          =   240
      Left            =   180
      TabIndex        =   5
      Top             =   480
      Width           =   2325
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir"
      Height          =   720
      Left            =   1665
      Picture         =   "ImprimiAvisoRegistroSPC.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   855
      Width           =   1095
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   315
      Left            =   1770
      TabIndex        =   1
      Top             =   90
      Width           =   1080
      _ExtentX        =   1905
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   315
      Left            =   3360
      TabIndex        =   3
      Top             =   90
      Width           =   1080
      _ExtentX        =   1905
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label Label2 
      Caption         =   "Ate"
      Height          =   315
      Left            =   2925
      TabIndex        =   2
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Clientes Fichados de "
      Height          =   315
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   1680
   End
End
Attribute VB_Name = "ImprimirAvisoRegistroSPC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If
End Sub

Private Sub Command1_Click()
On Error GoTo sdsjdk

With AvisoRegistro


ret = .cobranca.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
.cobranca.WindowState = crptMaximized
DataI = Date
 
If .Check1 = 1 Then
    .cobranca.SelectionFormula = "{areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and {areceber.dataresto} <=#" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# and {clientes_1.ultimaocorrencia} >=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {clientes_1.ultimaocorrencia} <=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {clientes_1.codultimaocorrencia}=10"
Else
   .cobranca.SelectionFormula = "{areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and dateadd('d'," & Val(.dias) & ",{areceber.dataresto}) <=#" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# and {clientes_1.ultimaocorrencia} >=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {clientes_1.ultimaocorrencia} <=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {clientes_1.codultimaocorrencia}=10"
End If


.cobranca.RetrieveDataFiles
.cobranca.Action = 1


If Check1.Value = 1 Then
   ret = .protocolo.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
   .protocolo.WindowState = crptMaximized
   DataI = Date
   '.protocolo.SelectionFormula = "{areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and dateadd('d',15,{areceber.dataresto}) <=#" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# and {clientes_1.ultimaocorrencia} >=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {clientes_1.ultimaocorrencia} <=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {clientes_1.codultimaocorrencia}=11"
   If .Check1 = 1 Then
      .protocolo.SelectionFormula = "{areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and {areceber.dataresto} <=#" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# and {clientes_1.ultimaocorrencia} >=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {clientes_1.ultimaocorrencia} <=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {clientes_1.codultimaocorrencia}=10"
   Else
      .protocolo.SelectionFormula = "{areceber.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {areceber.situacao}<>'Q' and dateadd('d'," & Val(.dias) & ",{areceber.dataresto}) <=#" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# and {clientes_1.ultimaocorrencia} >=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {clientes_1.ultimaocorrencia} <=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {clientes_1.codultimaocorrencia}=10"
   End If

   .protocolo.RetrieveDataFiles
   .protocolo.Action = 1

End If

End With
Exit Sub
sdsjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dataf_GotFocus()
DataF.SelStart = 0
DataF.SelLength = Len(DataF)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Check1.SetFocus
End If
End Sub

Private Sub datai_GotFocus()
DataI.SelStart = 0
DataI.SelLength = Len(DataI)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   DataF.SetFocus
End If
End Sub

Private Sub Form_Activate()
DataI = Date
DataF = Date
DataI.SetFocus
End Sub

