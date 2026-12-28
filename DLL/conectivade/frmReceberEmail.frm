VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "mswinsck.ocx"
Begin VB.Form frmReceberEmail 
   Caption         =   "Form1"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8685
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   8685
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Height          =   630
      Left            =   255
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   195
      Width           =   7095
   End
   Begin VB.ListBox List1 
      Height          =   1815
      Left            =   270
      TabIndex        =   1
      Top             =   1050
      Width           =   7110
   End
   Begin VB.CommandButton cmd_conect 
      Caption         =   "conectar"
      Height          =   390
      Left            =   7410
      TabIndex        =   0
      Top             =   210
      Width           =   930
   End
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   7275
      Top             =   360
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
End
Attribute VB_Name = "frmReceberEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Enum POP3States
    POP3_Connect
    POP3_USER
    POP3_PASS
    POP3_STAT
    POP3_RETR
    POP3_DELE
    POP3_QUIT
End Enum

Private m_State As POP3States

Private Sub cmd_conect_Click()
    Winsock1.Close
    Winsock1.LocalPort = 0
    
    'Winsock1.Connect "125.125.125.2", 9456
    Winsock1.Connect "pop.ig.com.br", 25
    
    
    m_State = POP3_Connect
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Winsock1.SendData "Quit" & vbCrLf
End Sub

Private Sub List1_Click()
    Text1.Text = List1.List(List1.ListIndex)
    Extrair
End Sub

Private Sub Winsock1_DataArrival(ByVal bytesTotal As Long)
    Dim X As Integer
    Dim strdata As String
    Dim pos, t, numMsg As Integer
    
    Winsock1.GetData strdata
    List1.AddItem strdata
    
                
    Text4 = Text4 + strdata
                
    'If Left$(strdata, 1) = "+" Then
        
        Select Case m_State
        Case POP3_Connect
            
            Winsock1.SendData "USER fernandozoe" & vbCrLf
            List1.AddItem strdata
            m_State = POP3_USER
        Case POP3_USER
            
            Winsock1.SendData "PASS " & "dinnamus" & vbCrLf
            List1.AddItem strdata
            m_State = POP3_PASS
        Case POP3_PASS
            
            Winsock1.SendData "STAT" & vbCrLf
            List1.AddItem strdata
            m_State = POP3_STAT
        Case POP3_STAT
            k = k + 1
            If k = 1 Then
                pos = InStr(5, strdata, " ", 1)  'Procura espaço
                t = pos - 5 'Determina tamanho da string, com o nº de msg
                numMsg = Mid$(strdata, 5, t) 'Numero de mensagens
            End If
            
            If numMsg > 0 Then MsgBox "Tem " & numMsg & " novas mensagens"
                
                
            For X = 1 To numMsg
                Winsock1.SendData "RETR " & X & vbCrLf
                DoEvents
                List1.AddItem strdata
                
            Next X
            
        
       ' Case POP3_R
       '         k = k + 1
       '         MsgBox k
       '         If k <= numMsg Then
       '             Winsock1.SendData "RETR " & k & vbCrLf
       '             DoEvents
       '         End If
       '         List1.AddItem strdata
       '         m_State = POP3_R
        Case Else
            
        End Select
            
    'End If
    Text3 = k
    
End Sub
Private Sub Winsock1_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
    If Number = 11001 Then
        MsgBox "Host não encontrado", , Number
    Else
        MsgBox Description, , Number
    End If
End Sub

Public Sub Extrair()
Dim p1, p2, p3, p4 As Integer
Dim c1, c2 As Integer
Dim k1, k2, k3 As Integer
Dim s1, s2, s3 As String
Dim nome, de, para, assunto, data As String


'From
p1 = InStr(1, Text1, "From:")

c1 = Len(Text1)
k1 = c1 - p1
s1 = Right(Text1, k1 + 1)
p2 = InStr(1, s1, "<")

nome = Mid(s1, 7, p2 - 7)
txt_name = nome

p3 = InStr(1, s1, ">")
de = Mid(s1, p2 + 1, p3 - p2 - 1)
txt_from = de


'To
p1 = InStr(1, s1, "To:")
p2 = InStr(1, s1, "Subject:")
para = Mid(s1, p1 + 5, p2 - p1 - 8)
txt_to = para

'Subject
p1 = InStr(1, s1, "Subject:")
p2 = InStr(1, s1, "Date:")
assunto = Mid(s1, p1 + 9, p2 - p1 - 11)
txt_subject = assunto

'Date
p1 = InStr(1, s1, "Date:")
data = Mid(s1, p1 + 6, 22)
txt_data = data

End Sub

