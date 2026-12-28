Attribute VB_Name = "sub_main"
'S|#||#|1|#||#|SWEDA MFD STxxxx|#|2|#|2|#|2|#|N|#|VENDA|#||#|DinnamuS Tecnologia|#|1|#|Orçamento|#|Check_Out|#|0
Sub Main()
On Error GoTo sdkjsk
    Dim vArr As Variant
    'If UCase(Trim(Command)) Like "*CHECKOUT_OFFLINE*" Then
       off_frmCargaCheckout.Show 1
    'End If
    
    Exit Sub
sdkjsk:
    MsgBox Err.Description
End Sub
