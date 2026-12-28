Attribute VB_Name = "DigitosVerificadores"

Public Function ValidaCpf(CPF As String) As String
    Dim Resto, digito, d1, d2, xx, i As Integer
    Dim MyCpf As String
    
    d1 = 0
    d2 = 0
    xx = 1
    MyCpf = Trim(StrTran(CPF, "-", ""))
    
    For i = 1 To Len(MyCpf)
        d1 = d1 + (11 - xx) * Val(Mid(MyCpf, i, 1))
        d2 = d2 + (12 - xx) * Val(Mid(MyCpf, i, 1))
        xx = xx + 1
    Next i
    Resto = d1 - (Int(d1 / 11) * 11)
    digito = IIf(Resto < 2, 0, 11 - Resto)
    d2 = d2 + 2 * digito
    Resto = d2 - (Int(d2 / 11) * 11)
    digito = Val(Right(Str(digito), 1) + Right(Str(IIf(Resto < 2, 0, 11 - Resto)), 1))
    'If digito <> Val(Right(MyCpf, 2)) Then
    ValidaCpf = digito
    'Else
    '    ValidaCpf = True
    'End If
    
End Function

Public Function StrTran(texto As Variant, Acha As Variant, Troca As Variant) As String

    Dim InicioString As Integer
    Dim FinalString As Integer
    Dim Temp As String

    If VarType(texto) <> vbString Or VarType(Acha) <> vbString Or VarType(Troca) <> vbString Then
        If VarType(texto) = vbNull Then
            Temp = ""
        Else
            Temp = texto
        End If
    ElseIf InStr(texto, Acha) = 0 Then
        Temp = texto
    Else
        Do
            InicioString = InStr(texto, Acha)
            FinalString = InicioString + IIf(Len(Acha) = 0, 1, Len(Acha))
            texto = Mid(texto, 1, InicioString - 1) & Troca & Mid(texto, FinalString)
        Loop While InStr(texto, Acha) <> 0
        Temp = texto
    End If
    StrTran = Temp
End Function


Function CalcCGC(CGC As String) As String
'[-----------------------------------------------]
'[--       Verificacao do digito do CGC        --]
'[-----------------------------------------------]
    wnumcgc = CGC
    wtottab = 0
    For i = 1 To 12
        wtabdig = Val(Mid(wnumcgc, i, 1)) * (2 + ((i Mod 2)))
        If wtabdig > 9 Then
            wtabdig = Val(Mid(Str(wtabdig), 2, 1)) + Val(Right(Str(wtabdig), 1))
        End If
        wtottab = wtottab + wtabdig
    Next
    wdigcor = 10 - (wtottab Mod 10)
    If wdigcor = 10 Then wdigcor = 0
    wnumcgc = Left(wnumcgc, 7) + Mid(Str(wdigcor), 2, 1) + Right(wnumcgc, 6)
    For i = 12 To 13
        wtottab = 0
        kk = 1
        For mm = i To 1 Step -1
            If kk = 9 Then
                kk = 2
            Else
                kk = kk + 1
            End If
            wtottab = wtottab + (Val(Mid(wnumcgc, mm, 1)) * kk)
        Next
        wdigcor = 11 - (wtottab Mod 11)
        If wdigcor = 10 Or wdigcor = 11 Then wdigcor = 0
        If i = 12 Then
            wnumcgc = Left(wnumcgc, 12) + Mid(Str(wdigcor), 2, 1)
        Else
            wnumcgc = Left(wnumcgc, 13) + Mid(Str(wdigcor), 2, 1)
        End If
    Next
    'If Right(CGC, 2) <> Right(wnumcgc, 2) Then
    CalcCGC = Right(wnumcgc, 2)
   ' Else
    '    CalcCGC = True
    'End If
    
End Function



