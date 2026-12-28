VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMessage 
   Caption         =   "Message"
   ClientHeight    =   4215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4965
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   4215
   ScaleWidth      =   4965
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.TreeView tvw 
      Height          =   4215
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   7435
      _Version        =   393217
      Indentation     =   529
      Style           =   7
      Appearance      =   1
   End
End
Attribute VB_Name = "frmMessage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = 27 Then Unload Me
End Sub

Private Sub Form_Load()
  Dim m As OSPOP3.Message
  Dim h As OSPOP3.Header
  Dim s
  Dim nd As Node
  Dim e As OSPOP3.Email
  Dim a As OSPOP3.Attachment
  Dim iCount As Integer
  Dim i As Integer
  Dim j As Integer

On Error GoTo err_handler
  tvw.Nodes.Clear
  i = frmSession.lvwMessages.SelectedItem.Text
  
  If frmSession.bHeadersOnly Then
    Set m = frmSession.oSession.GetMessageHeaders(i)
  Else
    Set m = frmSession.oSession.GetMessage(i)
  End If
  tvw.Nodes.Add , , "m" & i, "message " & i
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "from", "from"
  tvw.Nodes.Add "m" & i & "from", tvwChild, , "name: " & m.Sender.Name
  tvw.Nodes.Add "m" & i & "from", tvwChild, , "address: " & m.Sender.Address
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "to", "to"
  For Each e In m.Recipients
    Set nd = tvw.Nodes.Add("m" & i & "to", tvwChild, , "recipient")
    tvw.Nodes.Add nd.Index, tvwChild, , "name: " & e.Name
    tvw.Nodes.Add nd.Index, tvwChild, , "address: " & e.Address
  Next
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "cc", "cc"
  For Each e In m.RecipientsCC
    Set nd = tvw.Nodes.Add("m" & i & "cc", tvwChild, , "recipient")
    tvw.Nodes.Add nd.Index, tvwChild, , "name: " & e.Name
    tvw.Nodes.Add nd.Index, tvwChild, , "address: " & e.Address
  Next
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "subject", "subject"
  tvw.Nodes.Add "m" & i & "subject", tvwChild, , m.Subject
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "date", "date"
  tvw.Nodes.Add "m" & i & "date", tvwChild, , m.DateSent
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "ContentType", "Content-Type"
  tvw.Nodes.Add "m" & i & "ContentType", tvwChild, , m.ContentType
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "ContentTransferEncoding", "Content-Transfer-Encoding"
  tvw.Nodes.Add "m" & i & "ContentTransferEncoding", tvwChild, , m.ContentTransferEncoding
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "char", "Charset"
  tvw.Nodes.Add "m" & i & "char", tvwChild, , m.Charset
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "UIDL", "UIDL"
  tvw.Nodes.Add "m" & i & "UIDL", tvwChild, , m.UIDL
  
  tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "h", "headers"
  For Each h In m.Headers
    tvw.Nodes.Add "m" & i & "h", tvwChild, "m" & i & h.Name, h.Name
    For Each s In h.Values
      tvw.Nodes.Add "m" & i & h.Name, tvwChild, , s
    Next
  Next
  
  If Not frmSession.bHeadersOnly Then
    tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "body", "body"
    tvw.Nodes.Add "m" & i & "body", tvwChild, , m.Body
    
    tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "html", "html"
    tvw.Nodes.Add "m" & i & "html", tvwChild, , m.HTMLBody
    
    tvw.Nodes.Add "m" & i, tvwChild, "m" & i & "a", "attachments"
    For Each a In m.Attachments
      j = j + 1
      tvw.Nodes.Add "m" & i & "a", tvwChild, "m" & i & j, a.AttachmentName
      tvw.Nodes.Add "m" & i & j, tvwChild, , "ContentDisposition: " & a.ContentDisposition
      tvw.Nodes.Add "m" & i & j, tvwChild, , "ContentTransferEncoding: " & a.ContentTransferEncoding
      tvw.Nodes.Add "m" & i & j, tvwChild, , "ContentType: " & a.ContentType
      tvw.Nodes.Add "m" & i & j, tvwChild, , "FileName: " & a.FileName
      tvw.Nodes.Add "m" & i & j, tvwChild, , "Body: " & a.Body
      'a.Save App.Path & "\" & a.FileName 'uncomment to save an attachment
    Next
    
    'm.Save App.Path & "\" & m.UIDL & ".eml" 'uncomment to save the message
  End If
  
  For Each nd In tvw.Nodes
    If Right(nd.Key, 1) <> "h" Then nd.Expanded = True 'do not expand headers
  Next
  tvw.Nodes(1).Selected = True

err_handler:
  If Err.Number <> 0 Then MsgBox "Error " & Err.Number & ": " & Err.Description
End Sub

Private Sub Form_Resize()
  With tvw
    .Left = 0
    .Top = 0
    .Height = Height - 420
    .Width = Width - 120
  End With
End Sub

