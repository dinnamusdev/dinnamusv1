Attribute VB_Name = "Module2"
Function RetornaDiasUteisMI(DataInicial As Date, DataFinal As Date)
'
' By Vinicius Nascimento
' Projeto RedeCard;
'  Retorna a quantidade de dias uteis entre duas datas, de acordo abaixo:
'    "Segunda a sabado, das 8h as 22h, incluindo feriados e datas especiais a exemplo do
'    dia das maes, Natal, dia das criancas, entre outras"

Dim i As Double, qtdDiasUteis As Integer

qtdDiasUteis = 0

For i = DateValue(DataInicial) + 1 To DateValue(DataFinal)

    If Weekday(i) <> 1 And Weekday(i) <> 7 Then      'nao eh domingo e nem sabado
       If Not DataCheck(i) Then
            qtdDiasUteis = qtdDiasUteis + 1
        End If
    End If

Next

RetornaDiasUteisMI = qtdDiasUteis

End Function

    Function DataCheck(Data) As Boolean

        On Error GoTo Err_DataCheck

    '   Esta função tem como objetivo verificar se a data inserida
    '   é um feriado brasileiro, retornando True em caso positivo.

        If IsNull(Data) Then Exit Function

        Dim A%, B%, c%, d%, e%, f%, g%, h%, i%, j%, k%, l%, m%, p%, q%
        Dim intAno As Integer, intConta As Integer
        Dim Pascoa As Date, varData(12) As Date

        DataCheck = False
        intAno = Year(CDate(Data))

    '   Calcula a data da Páscoa
        If intAno >= 1583 Then  ' Jean Baptiste Joseph Delambre (1749-1822)
            A = intAno Mod 19
            B = Fix(intAno / 100)
            c = intAno Mod 100
            d = Fix(B / 4)
            e = B Mod 4
            f = Fix((B + 8) / 25)
            g = Fix((B - f + 1) / 3)
            h = (19 * A + B - d - g + 15) Mod 30
            i = Fix(c / 4)
            k = c Mod 4
            l = (32 + 2 * e + 2 * i - h - k) Mod 7
            m = Fix((A + 11 * h + 22 * l) / 451)
            p = Fix((h + l - 7 * m + 114) / 31)
            q = (h + l - 7 * m + 114) Mod 31
            Pascoa = DateSerial(intAno, p, q + 1)

        Else  ' Calendário Juliano
            A = intAno Mod 4
            B = intAno Mod 7
            c = intAno Mod 19
            d = (19 * c + 15) Mod 30
            e = (2 * A + 4 * B - d + 34) Mod 7
            f = Fix((d + e + 114) / 31)
            g = (d + e + 114) Mod 31
            Pascoa = DateSerial(intAno, f, g + 1)
        End If

    '   Define feriados móveis
        varData(0) = Pascoa - 48   ' Segunda-feira de Carnaval
        varData(1) = Pascoa - 47   ' Terça-feira de Carnaval
        varData(2) = Pascoa - 2    ' Paixão de Cristo
        varData(3) = Pascoa        ' Páscoa
        varData(4) = Pascoa + 60   ' Corpus Christi

    '   Feriados Nacionais (lei 10.607/2002)
        varData(5) = CDate("01/01/" & intAno)   ' Confraternização Universal
        varData(6) = CDate("21/04/" & intAno)   ' Tiradentes
        varData(7) = CDate("01/05/" & intAno)   ' Dia do trabalho
        varData(8) = CDate("07/09/" & intAno)   ' Independência
        varData(9) = CDate("12/10/" & intAno)   ' Padroeira do Brasil
        varData(10) = CDate("02/11/" & intAno)  ' Finados
        varData(11) = CDate("15/11/" & intAno)  ' Proclamação da República
        varData(12) = CDate("25/12/" & intAno)  ' Natal
        '... Insira aqui os feriados regionais e altere o tamanho da matriz

    '   Verifica data
        For intConta = 0 To UBound(varData)
            If CDate(Data) = varData(intConta) Then
                DataCheck = True
            End If
        Next

Sai:
        Exit Function

Err_DataCheck:
        MsgBox "Erro: " & Err.Number & " - " & Err.Description
        Resume Sai
End Function
