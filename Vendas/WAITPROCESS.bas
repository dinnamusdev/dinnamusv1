Attribute VB_Name = "Module9"
'<<< CONSTANTS >>>
Private Const SYNCHRONIZE As Long = &H100000
Private Const INFINITE As Long = &HFFFF

'<<< DECLARES >>>
Private Declare Function CloseHandle _
                Lib "kernel32" _
                (ByVal hObject As Long) As Long

Private Declare Function OpenProcess _
                Lib "kernel32" _
                (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, _
                ByVal dwProcessId As Long) As Long

Private Declare Function WaitForSingleObject _
                Lib "kernel32" _
                (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long

'Waits for Shelled program to finish before returning control to the main app.
Public Sub WaitForAppTerminate(hProcID As Long)
   Dim hProcess As Long
   
   hProcess = OpenProcess(SYNCHRONIZE, 0, hProcID)
   
   If hProcess <> 0 Then
      'The following commented lines should be used in a real app that is suspended,
      'they remove the form the Task list and hide it from the user. This is because
      'the project is truly frozen while waiting for the other app to finish.
      'Call Me.Hide
      'App.TaskVisible = False
      Call WaitForSingleObject(hProcess, INFINITE)
      Call CloseHandle(hProcess)
      'App.TaskVisible = True
      'Call Me.Show
   End If
   
End Sub
