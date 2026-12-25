Code chuyển số thành chữ excel 

Option Explicit

Private Const MAX_DIGITS As Long = 300

Public Function SoThanhChu(ByVal giaTri As Variant, _
                           Optional ByVal donVi As Variant, _
                           Optional ByVal cheDoDau As String = "AUTO") As String
    Dim raw As String
    Dim normalized As String
    Dim integerPart As String
    Dim fractionPart As String
    Dim result As String
    Dim unitText As String
    Dim decimalSeparator As String
    Dim isNegative As Boolean
    Dim isValid As Boolean
    Dim dotPos As Long
    Dim valueType As VbVarType

    If IsNull(giaTri) Or IsEmpty(giaTri) Or IsError(giaTri) Then
        SoThanhChu = "Invalid input"
        Exit Function
    End If

    If IsMissing(donVi) Then
        unitText = Word("DONG")
    ElseIf IsNull(donVi) Or IsEmpty(donVi) Then
        unitText = ""
    Else
        unitText = CStr(donVi)
    End If

    valueType = VarType(giaTri)

    If valueType = vbString Then
        raw = Trim$(CStr(giaTri))
    ElseIf IsNumeric(giaTri) _
       And valueType <> vbDate _
       And valueType <> vbBoolean Then

        raw = CStr(giaTri)
        decimalSeparator = Mid$(CStr(1.5), 2, 1)
        raw = Replace(raw, decimalSeparator, ".")
        cheDoDau = "RAW"
    Else
        SoThanhChu = "Invalid input"
        Exit Function
    End If

    normalized = NormalizeNumber(raw, cheDoDau, isValid)

    If Not isValid Then
        SoThanhChu = "Invalid or ambiguous number format"
        Exit Function
    End If

    If Left$(normalized, 1) = "-" Then
        isNegative = True
        normalized = Mid$(normalized, 2)
    End If

    dotPos = InStr(1, normalized, ".")

    If dotPos > 0 Then
        integerPart = Left$(normalized, dotPos - 1)
        fractionPart = Mid$(normalized, dotPos + 1)
    Else
        integerPart = normalized
        fractionPart = ""
    End If

    If integerPart = "" Then integerPart = "0"

    Do While Len(integerPart) > 1 And Left$(integerPart, 1) = "0"
        integerPart = Mid$(integerPart, 2)
    Loop

    Do While Len(fractionPart) > 0 And Right$(fractionPart, 1) = "0"
        fractionPart = Left$(fractionPart, Len(fractionPart) - 1)
    Loop

    If Len(integerPart) > MAX_DIGITS _
       Or Len(fractionPart) > MAX_DIGITS Then
        SoThanhChu = "Number exceeds processing limit"
        Exit Function
    End If

    If integerPart = "0" And fractionPart = "" Then
        isNegative = False
    End If

    result = ReadInteger(integerPart)

    If result = "" Then
        SoThanhChu = "Invalid input"
        Exit Function
    End If

    If fractionPart <> "" Then
        result = result & " " & Word("PHAY") & " " & ReadFraction(fractionPart)
    End If

    If unitText <> "" Then result = result & " " & unitText
    If isNegative Then result = Word("AM") & " " & result

    SoThanhChu = CapitalizeFirst(result)
End Function

Private Function NormalizeNumber(ByVal raw As String, _
                                 ByVal modeName As String, _
                                 ByRef isValid As Boolean) As String
    Dim s As String
    Dim numberPart As String
    Dim mantissa As String
    Dim exponentPart As String
    Dim mode As String
    Dim isNegative As Boolean
    Dim negativeParentheses As Boolean
    Dim exponentPos As Long

    isValid = False

    s = Replace(raw, ChrW(160), " ")
    s = Replace(s, ChrW(&H202F), " ")
    s = Trim$(s)

    If Len(s) = 0 Then Exit Function

    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
        negativeParentheses = True
        s = Trim$(Mid$(s, 2, Len(s) - 2))
    End If

    If Left$(s, 1) = "-" Then
        isNegative = True
        s = Trim$(Mid$(s, 2))
    ElseIf Left$(s, 1) = "+" Then
        s = Trim$(Mid$(s, 2))
    End If

    If negativeParentheses Then isNegative = True
    If Len(s) = 0 Then Exit Function

    mode = UCase$(Trim$(modeName))
    exponentPos = InStr(1, s, "E", vbTextCompare)

    If exponentPos > 0 Then
        If InStr(exponentPos + 1, s, "E", vbTextCompare) > 0 Then Exit Function

        mantissa = Left$(s, exponentPos - 1)
        exponentPart = Mid$(s, exponentPos + 1)

        If Len(mantissa) = 0 Then Exit Function
        If InStr(mantissa, "+") > 0 Or InStr(mantissa, "-") > 0 Then Exit Function

        Select Case mode
            Case "VI"
                numberPart = NormalizeWithSeparators(mantissa, ",", ".", isValid)
            Case "US"
                numberPart = NormalizeWithSeparators(mantissa, ".", ",", isValid)
            Case "RAW"
                numberPart = NormalizeWithSeparators(mantissa, ".", "", isValid)
            Case "AUTO"
                numberPart = NormalizeScientificMantissa(mantissa, isValid)
            Case Else
                Exit Function
        End Select

        If Not isValid Then Exit Function

        numberPart = ExpandExponent(numberPart, exponentPart, isValid)
        If Not isValid Then Exit Function
    Else
        If InStr(s, "+") > 0 Or InStr(s, "-") > 0 Then Exit Function

        Select Case mode
            Case "VI"
                numberPart = NormalizeWithSeparators(s, ",", ".", isValid)
            Case "US"
                numberPart = NormalizeWithSeparators(s, ".", ",", isValid)
            Case "RAW"
                numberPart = NormalizeWithSeparators(s, ".", "", isValid)
            Case "AUTO"
                numberPart = NormalizeAuto(s, isValid)
            Case Else
                Exit Function
        End Select

        If Not isValid Then Exit Function
    End If

    If isNegative Then numberPart = "-" & numberPart
    NormalizeNumber = numberPart
End Function

Private Function NormalizeAuto(ByVal s As String, _
                               ByRef isValid As Boolean) As String
    Dim dotPos As Long
    Dim commaPos As Long
    Dim dotCount As Long
    Dim commaCount As Long
    Dim integerText As String
    Dim fractionText As String
    Dim decimalMark As String
    Dim groupMark As String

    isValid = False
    dotPos = InStr(1, s, ".")
    commaPos = InStr(1, s, ",")
    dotCount = CountChar(s, ".")
    commaCount = CountChar(s, ",")

    If dotPos > 0 And commaPos > 0 Then
        If dotPos > commaPos Then
            decimalMark = "."
            groupMark = ","
        Else
            decimalMark = ","
            groupMark = "."
        End If
    ElseIf dotPos > 0 Or commaPos > 0 Then
        If dotPos > 0 Then
            integerText = Left$(s, dotPos - 1)
            fractionText = Mid$(s, dotPos + 1)

            If dotCount > 1 Then
                decimalMark = ""
                groupMark = "."
            ElseIf Len(fractionText) = 3 _
               And Len(integerText) <= 3 _
               And integerText <> "" _
               And integerText <> "0" Then
                Exit Function
            Else
                decimalMark = "."
                groupMark = ""
            End If
        Else
            integerText = Left$(s, commaPos - 1)
            fractionText = Mid$(s, commaPos + 1)

            If commaCount > 1 Then
                decimalMark = ""
                groupMark = ","
            ElseIf Len(fractionText) = 3 _
               And Len(integerText) <= 3 _
               And integerText <> "" _
               And integerText <> "0" Then
                Exit Function
            Else
                decimalMark = ","
                groupMark = ""
            End If
        End If
    Else
        decimalMark = ""
        groupMark = ""
    End If

    NormalizeAuto = NormalizeWithSeparators(s, decimalMark, groupMark, isValid)
End Function

Private Function NormalizeScientificMantissa(ByVal s As String, _
                                             ByRef isValid As Boolean) As String
    Dim dotPos As Long
    Dim commaPos As Long
    Dim dotCount As Long
    Dim commaCount As Long
    Dim integerText As String
    Dim fractionText As String

    isValid = False
    dotPos = InStr(1, s, ".")
    commaPos = InStr(1, s, ",")
    dotCount = CountChar(s, ".")
    commaCount = CountChar(s, ",")

    If dotPos > 0 And commaPos > 0 Then
        If dotPos > commaPos Then
            NormalizeScientificMantissa = _
                NormalizeWithSeparators(s, ".", ",", isValid)
        Else
            NormalizeScientificMantissa = _
                NormalizeWithSeparators(s, ",", ".", isValid)
        End If
    ElseIf dotPos > 0 Then
        If dotCount > 1 Then
            NormalizeScientificMantissa = _
                NormalizeWithSeparators(s, "", ".", isValid)
        Else
            integerText = Left$(s, dotPos - 1)
            fractionText = Mid$(s, dotPos + 1)

            If Len(fractionText) = 3 _
               And Len(integerText) <= 3 _
               And integerText <> "" _
               And integerText <> "0" Then Exit Function

            NormalizeScientificMantissa = _
                NormalizeWithSeparators(s, ".", "", isValid)
        End If
    ElseIf commaPos > 0 Then
        If commaCount > 1 Then
            NormalizeScientificMantissa = _
                NormalizeWithSeparators(s, "", ",", isValid)
        Else
            integerText = Left$(s, commaPos - 1)
            fractionText = Mid$(s, commaPos + 1)

            If Len(fractionText) = 3 _
               And Len(integerText) <= 3 _
               And integerText <> "" _
               And integerText <> "0" Then Exit Function

            NormalizeScientificMantissa = _
                NormalizeWithSeparators(s, ",", "", isValid)
        End If
    Else
        NormalizeScientificMantissa = _
            NormalizeWithSeparators(s, "", "", isValid)
    End If
End Function

Private Function NormalizeWithSeparators(ByVal s As String, _
                                         ByVal decimalMark As String, _
                                         ByVal groupMark As String, _
                                         ByRef isValid As Boolean) As String
    Dim decimalPos As Long
    Dim integerText As String
    Dim fractionText As String

    isValid = False

    If decimalMark <> "" Then
        decimalPos = InStr(1, s, decimalMark)

        If decimalPos > 0 Then
            If InStr(decimalPos + 1, s, decimalMark) > 0 Then Exit Function

            integerText = Left$(s, decimalPos - 1)
            fractionText = Mid$(s, decimalPos + 1)

            If fractionText = "" Or Not IsDigits(fractionText) Then Exit Function
        Else
            integerText = s
            fractionText = ""
        End If
    Else
        integerText = s
        fractionText = ""
    End If

    If integerText = "" Then integerText = "0"

    If InStr(integerText, " ") > 0 Then
        If groupMark <> "" And InStr(integerText, groupMark) > 0 Then Exit Function
        If Not IsValidGrouping(integerText, " ") Then Exit Function
        integerText = Replace(integerText, " ", "")
    End If

    If groupMark <> "" And InStr(1, integerText, groupMark) > 0 Then
        If Not IsValidGrouping(integerText, groupMark) Then Exit Function
        integerText = Replace(integerText, groupMark, "")
    ElseIf Not IsDigits(integerText) Then
        Exit Function
    End If

    If Not IsDigits(integerText) Then Exit Function

    isValid = True

    If fractionText <> "" Then
        NormalizeWithSeparators = integerText & "." & fractionText
    Else
        NormalizeWithSeparators = integerText
    End If
End Function

Private Function IsValidGrouping(ByVal s As String, _
                                 ByVal groupMark As String) As Boolean
    Dim groups As Variant
    Dim i As Long

    groups = Split(s, groupMark)

    If UBound(groups) < 1 Then Exit Function
    If Len(groups(0)) < 1 Or Len(groups(0)) > 3 Then Exit Function
    If Not IsDigits(CStr(groups(0))) Then Exit Function
    If Len(groups(0)) > 1 And Left$(CStr(groups(0)), 1) = "0" Then Exit Function

    For i = 1 To UBound(groups)
        If Len(groups(i)) <> 3 Then Exit Function
        If Not IsDigits(CStr(groups(i))) Then Exit Function
    Next i

    IsValidGrouping = True
End Function

Private Function ExpandExponent(ByVal numberText As String, _
                                ByVal exponentText As String, _
                                ByRef isValid As Boolean) As String
    Dim negativeExponent As Boolean
    Dim exponentValue As Long
    Dim dotPos As Long
    Dim newDotPos As Long
    Dim digits As String
    Dim result As String
    Dim fractionText As String

    isValid = False

    If Len(exponentText) = 0 Then Exit Function

    If Left$(exponentText, 1) = "+" Then
        exponentText = Mid$(exponentText, 2)
    ElseIf Left$(exponentText, 1) = "-" Then
        negativeExponent = True
        exponentText = Mid$(exponentText, 2)
    End If

    If Len(exponentText) = 0 Then Exit Function
    If Not IsDigits(exponentText) Then Exit Function

    Do While Len(exponentText) > 1 And Left$(exponentText, 1) = "0"
        exponentText = Mid$(exponentText, 2)
    Loop

    If Len(exponentText) > 3 Then Exit Function

    exponentValue = CLng(exponentText)
    If negativeExponent Then exponentValue = -exponentValue
    If exponentValue < -300 Or exponentValue > 300 Then Exit Function

    dotPos = InStr(1, numberText, ".")

    If dotPos > 0 Then
        newDotPos = dotPos - 1 + exponentValue
        digits = Replace(numberText, ".", "")
    Else
        newDotPos = Len(numberText) + exponentValue
        digits = numberText
    End If

    If newDotPos <= 0 Then
        result = "0." & String$(-newDotPos, "0") & digits
    ElseIf newDotPos >= Len(digits) Then
        result = digits & String$(newDotPos - Len(digits), "0")
    Else
        result = Left$(digits, newDotPos) & "." & Mid$(digits, newDotPos + 1)
    End If

    dotPos = InStr(1, result, ".")
    If dotPos > 0 Then
        fractionText = Mid$(result, dotPos + 1)
        If Len(fractionText) > MAX_DIGITS Then Exit Function
    End If

    isValid = True
    ExpandExponent = result
End Function

Private Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long
    Dim charCode As Long

    If Len(s) = 0 Then Exit Function

    For i = 1 To Len(s)
        charCode = AscW(Mid$(s, i, 1))
        If charCode < 48 Or charCode > 57 Then Exit Function
    Next i

    IsDigits = True
End Function

Private Function CountChar(ByVal s As String, ByVal charToCount As String) As Long
    CountChar = Len(s) - Len(Replace(s, charToCount, ""))
End Function

Private Function ReadInteger(ByVal digits As String) As String
    Do While Len(digits) > 1 And Left$(digits, 1) = "0"
        digits = Mid$(digits, 2)
    Loop

    If digits = "" Or digits = "0" Then
        ReadInteger = Word("KHONG")
    Else
        ReadInteger = ReadBlock(digits, False)
    End If
End Function

Private Function ReadBlock(ByVal digits As String, _
                           ByVal hasHigher As Boolean) As String
    Dim result As String
    Dim padded As String
    Dim groupText As String
    Dim i As Long
    Dim groupValue As Long

    Do While Len(digits) > 1 And Left$(digits, 1) = "0"
        digits = Mid$(digits, 2)
    Loop

    If digits = "" Or digits = "0" Then Exit Function

    If Len(digits) > 9 Then
        result = ReadBlock(Left$(digits, Len(digits) - 9), hasHigher)

        If result <> "" Then result = result & " "
        result = result & Word("TY")

        groupText = ReadBlock(Right$(digits, 9), True)
        If groupText <> "" Then result = result & ", " & groupText
    Else
        padded = Right$("000000000" & digits, 9)

        For i = 0 To 2
            groupValue = CLng(Mid$(padded, i * 3 + 1, 3))

            If groupValue > 0 Then
                If result <> "" Then result = result & ", "
                result = result & ReadThreeDigits(groupValue, hasHigher)

                If i = 0 Then
                    result = result & " " & Word("TRIEU")
                ElseIf i = 1 Then
                    result = result & " " & Word("NGHIN")
                End If

                hasHigher = True
            End If
        Next i
    End If

    ReadBlock = Trim$(result)
End Function

Private Function ReadThreeDigits(ByVal value As Long, _
                                 ByVal readHundreds As Boolean) As String
    Dim hundreds As Long
    Dim tens As Long
    Dim units As Long
    Dim result As String

    hundreds = value \ 100
    tens = (value Mod 100) \ 10
    units = value Mod 10

    If hundreds > 0 Then
        result = NumberWord(hundreds) & " " & Word("TRAM")
    ElseIf readHundreds Then
        result = Word("KHONG") & " " & Word("TRAM")
    End If

    If tens = 0 Then
        If units > 0 Then
            If readHundreds Or hundreds > 0 Then
                result = result & " " & Word("LINH") & " " & NumberWord(units)
            Else
                result = NumberWord(units)
            End If
        End If
    ElseIf tens = 1 Then
        result = result & " " & Word("MUOI")

        If units = 1 Then
            result = result & " " & NumberWord(1)
        ElseIf units = 5 Then
            result = result & " " & Word("LAM")
        ElseIf units > 0 Then
            result = result & " " & NumberWord(units)
        End If
    Else
        result = result & " " & NumberWord(tens) & " " & Word("MUOI2")

        If units = 1 Then
            result = result & " " & Word("MOT2")
        ElseIf units = 5 Then
            result = result & " " & Word("LAM")
        ElseIf units > 0 Then
            result = result & " " & NumberWord(units)
        End If
    End If

    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop

    ReadThreeDigits = Trim$(result)
End Function

Private Function NumberWord(ByVal value As Long) As String
    Select Case value
        Case 0: NumberWord = Word("KHONG")
        Case 1: NumberWord = Word("MOT")
        Case 2: NumberWord = "hai"
        Case 3: NumberWord = "ba"
        Case 4: NumberWord = Word("BON")
        Case 5: NumberWord = Word("NAM")
        Case 6: NumberWord = Word("SAU")
        Case 7: NumberWord = Word("BAY")
        Case 8: NumberWord = Word("TAM")
        Case 9: NumberWord = Word("CHIN")
    End Select
End Function

Private Function ReadFraction(ByVal digits As String) As String
    Dim i As Long
    Dim result As String

    For i = 1 To Len(digits)
        If i > 1 Then result = result & " "
        result = result & NumberWord(CLng(Mid$(digits, i, 1)))
    Next i

    ReadFraction = result
End Function

Private Function CapitalizeFirst(ByVal text As String) As String
    Dim negativeWord As String

    If Len(text) = 0 Then
        CapitalizeFirst = ""
        Exit Function
    End If

    negativeWord = Word("AM")

    If Left$(text, Len(negativeWord)) = negativeWord Then
        CapitalizeFirst = W(&HC2) & Mid$(text, 2)
    Else
        CapitalizeFirst = UCase$(Left$(text, 1)) & Mid$(text, 2)
    End If
End Function

Private Function Word(ByVal key As String) As String
    Select Case key
        Case "KHONG": Word = "kh" & W(&HF4) & "ng"
        Case "MOT": Word = "m" & W(&H1ED9) & "t"
        Case "BON": Word = "b" & W(&H1ED1) & "n"
        Case "NAM": Word = "n" & W(&H103) & "m"
        Case "SAU": Word = "s" & W(&HE1) & "u"
        Case "BAY": Word = "b" & W(&H1EA3) & "y"
        Case "TAM": Word = "t" & W(&HE1) & "m"
        Case "CHIN": Word = "ch" & W(&HED) & "n"
        Case "TRAM": Word = "tr" & W(&H103) & "m"
        Case "MUOI": Word = "m" & W(&H1B0) & W(&H1EDD) & "i"
        Case "MUOI2": Word = "m" & W(&H1B0) & W(&H1A1) & "i"
        Case "LAM": Word = "l" & W(&H103) & "m"
        Case "MOT2": Word = "m" & W(&H1ED1) & "t"
        Case "NGHIN": Word = "ngh" & W(&HEC) & "n"
        Case "TRIEU": Word = "tri" & W(&H1EC7) & "u"
        Case "TY": Word = "t" & W(&H1EF7)
        Case "AM": Word = W(&HE2) & "m"
        Case "DONG": Word = W(&H111) & W(&H1ED3) & "ng"
        Case "PHAY": Word = "ph" & W(&H1EA9) & "y"
        Case "LINH": Word = "linh"
    End Select
End Function

Private Function W(ByVal codePoint As Long) As String
    W = ChrW(codePoint)
End Function

