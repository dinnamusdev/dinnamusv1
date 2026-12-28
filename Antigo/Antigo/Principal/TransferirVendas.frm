VERSION 5.00
Begin VB.Form TransferirVendas 
   Caption         =   "Exportar Movimento Diario"
   ClientHeight    =   2160
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6330
   LinkTopic       =   "Form2"
   ScaleHeight     =   2160
   ScaleWidth      =   6330
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Opções de Exportação"
      Height          =   1155
      Left            =   90
      TabIndex        =   4
      Top             =   855
      Width           =   2535
      Begin VB.OptionButton opDiaria 
         Caption         =   "Exportação Diaria"
         Height          =   210
         Left            =   150
         TabIndex        =   6
         Top             =   765
         Value           =   -1  'True
         Width           =   1650
      End
      Begin VB.OptionButton opCompleta 
         Caption         =   "Exportação Completa"
         Height          =   210
         Left            =   165
         TabIndex        =   5
         Top             =   375
         Width           =   2175
      End
   End
   Begin VB.CommandButton btCaminhos 
      Caption         =   "..."
      Height          =   360
      Left            =   5670
      TabIndex        =   3
      Top             =   405
      Width           =   645
   End
   Begin VB.TextBox txtCaminho 
      Height          =   345
      Left            =   90
      TabIndex        =   1
      Top             =   405
      Width           =   5580
   End
   Begin VB.CommandButton cmdTransferir 
      Caption         =   "Exportar Agora"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   3180
      TabIndex        =   0
      Top             =   960
      Width           =   2250
   End
   Begin VB.Label lblStatus 
      Height          =   360
      Left            =   2745
      TabIndex        =   7
      Top             =   1590
      Width           =   3450
   End
   Begin VB.Label Label1 
      Caption         =   "Local de Gravação do Arquivo"
      Height          =   225
      Left            =   120
      TabIndex        =   2
      Top             =   135
      Width           =   3465
   End
End
Attribute VB_Name = "TransferirVendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btCaminhos_Click()
SalvarArqMov.vFormulario = "TransferirVendas"
SalvarArqMov.Show 1
End Sub

Private Sub cmdTransferir_Click()
If Len(Trim(txtCaminho)) > 0 Then
   GerarArquivoDeBackup txtCaminho, IIf(opCompleta.Value = True, 1, 2)
End If
End Sub


Function GerarArquivoDeBackup(cCaminho As String, nTipo As Integer)

On Error GoTo dkfjdfkdj

If MsgBox("Confirma a realização da Exportação ?", vbYesNo + vbInformation, "Exportação") = vbNo Then Exit Function

Dim connBackup As New ADODB.Connection
Dim cStringSQL As String
lblStatus = "Gerando arquivo. Aguarde"
DoEvents
 
connBackup.Open "FILE NAME=cnxdinnamus.cnx"

 

If connBackup.Execute("select count(*) TotalTransfComplelta from HistoricoTransferencias where tipo=1")!TotalTransfComplelta = 0 Then
    If MsgBox("É necessário realizar pelo menos uma exportação completa" & vbCrLf & "Deseja realiza-la agora ?", vbInformation + vbYesNo, "Exportação Completa") = vbYes Then
       DoEvents
       opCompleta.Value = True
       nTipo = 1
    Else
        Exit Function
    End If
End If
If nTipo = 1 Then
   cStringSQL = "BACKUP DATABASE PRINCIPAL " & _
                   "TO DISK = '" & cCaminho & "\PRINCIPAL" & String(3 - Trim(CStr(Form1.lojaAtual.Recordset!Codigo)), "0") & Trim(CStr(Form1.lojaAtual.Recordset!Codigo)) & Format(Date, "DDMMYY") & ".DIN' With INIT"
                    
Else
    cStringSQL = "BACKUP DATABASE PRINCIPAL " & _
                 "TO DISK = '" & cCaminho & "\PRINCIPAL " & String(3 - Trim(CStr(Form1.lojaAtual.Recordset!Codigo)), "0") & Trim(CStr(Form1.lojaAtual.Recordset!Codigo)) & Format(Date, "DDMMYY") & ".DIN' With DIFFERENTIAL"
 
End If

connBackup.Execute cStringSQL
connBackup.Execute "INSERT INTO HistoricoTransferencias (tipo,data,usuario) values (" & nTipo & ",'" & Format(Date, "mm/dd/yy") & "'," & Form1.CodUsuario & ")"


If connBackup.Errors.Count > 0 Then
  
   lblStatus = "Ocorreu(ram) falha(s) durante o processo de Exportação"
Else
   
   lblStatus = "Exportação concluida com SUCESSO !!!"
End If

connBackup.Close

Exit Function
dkfjdfkdj:
MsgBox Err.Description
Resume Next

End Function
