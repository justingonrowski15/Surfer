Attribute VB_Name = "modComNumbersToWords"
Option Explicit

Dim bNumToWordInit As Boolean

Dim strNumberWords(19) As String
Dim strNumberGroups(10) As String
Dim strNumberTenWords(2 To 9) As String
Dim strNumberHundred As String

Private Function InitNumToWords() As Boolean

    'array for values 0 to 19
    strNumberWords(0) = "zero"
    strNumberWords(1) = "one"
    strNumberWords(2) = "two"
    strNumberWords(3) = "three"
    strNumberWords(4) = "four"
    strNumberWords(5) = "five"
    strNumberWords(6) = "six"
    strNumberWords(7) = "seven"
    strNumberWords(8) = "eight"
    strNumberWords(9) = "nine"
    strNumberWords(10) = "ten"
    strNumberWords(11) = "eleven"
    strNumberWords(12) = "twelve"
    strNumberWords(13) = "thirteen"
    strNumberWords(14) = "fourteen"
    strNumberWords(15) = "fifteen"
    strNumberWords(16) = "sixteen"
    strNumberWords(17) = "seventeen"
    strNumberWords(18) = "eightteen"
    strNumberWords(19) = "nineteen"
    
    'array for 10's digit
    strNumberTenWords(2) = "twenty"
    strNumberTenWords(3) = "thirty"
    strNumberTenWords(4) = "forty"
    strNumberTenWords(5) = "fifty"
    strNumberTenWords(6) = "sixty"
    strNumberTenWords(7) = "seventy"
    strNumberTenWords(8) = "eighty"
    strNumberTenWords(9) = "ninety"
    
    strNumberHundred = "hundred"
    
    
    'array for number groups
    strNumberGroups(1) = "thousand"
    strNumberGroups(2) = "million"
    strNumberGroups(3) = "billion"
    strNumberGroups(4) = "trillion"
    
    'set flag
    bNumToWordInit = True

End Function

Private Function InitNumToWords_HUN() As Boolean

    'array for values 0 to 19
    strNumberWords(0) = "nulla"
    strNumberWords(1) = "egy"
    strNumberWords(2) = "kettõ"
    strNumberWords(3) = "három"
    strNumberWords(4) = "négy"
    strNumberWords(5) = "öt"
    strNumberWords(6) = "hat"
    strNumberWords(7) = "hét"
    strNumberWords(8) = "nyolc"
    strNumberWords(9) = "kilenc"
    strNumberWords(10) = "tíz"
    strNumberWords(11) = "tizenegy"
    strNumberWords(12) = "tizenkettõ"
    strNumberWords(13) = "tizenhárom"
    strNumberWords(14) = "tizennégy"
    strNumberWords(15) = "tizenöt"
    strNumberWords(16) = "tizenhat"
    strNumberWords(17) = "tizenhét"
    strNumberWords(18) = "tizennyolc"
    strNumberWords(19) = "tizenkilenc"
    
    'array for 10's digit
    strNumberTenWords(2) = "huszon"   'húsz
    strNumberTenWords(3) = "harminc"
    strNumberTenWords(4) = "negyven"
    strNumberTenWords(5) = "ötven"
    strNumberTenWords(6) = "hatvan"
    strNumberTenWords(7) = "hetven"
    strNumberTenWords(8) = "nyolcvan"
    strNumberTenWords(9) = "kilencven"
    
    strNumberHundred = "száz"
    
    
    'array for number groups
    strNumberGroups(1) = "ezer"
    strNumberGroups(2) = "millió"
    strNumberGroups(3) = "milliárd"
    strNumberGroups(4) = "trilliárd"
    
    'set flag
    InitNumToWords_HUN = True

End Function



Public Function NumberToWords(ByVal vNumber, Optional bMoney As Boolean = False) As String

    Dim strTemp As String
    Dim strChar As String
    Dim strWhole As String
    Dim strDecimal As String
    
    Dim lNumberGroupCount As Long
    Dim lDecimalPos As Long
    Dim loop1 As Long
    Dim dTemp As Double
    
    
    'intiqalize the arrays (if not yet done)
    If Not bNumToWordInit Then
        InitNumToWords_HUN
    End If
    
    'make sure it's a valid number
    If Not IsNumeric(vNumber) Then
        NumberToWords = "Invalid Number"
        Exit Function
    End If
    If Abs(Val(vNumber)) >= 999999999999999# Then
        NumberToWords = "Number too big"
        Exit Function
    End If
    
    strTemp = CStr(vNumber)
    
    'clean up non-numerics
    strTemp = Replace(strTemp, "$", "")
    strTemp = Replace(strTemp, ",", "")
    strTemp = Replace(strTemp, " ", "")
    
    'convert '(number)' to '-number'
    If Left$(strTemp, 1) = "(" And Right$(strTemp, 1) = ")" Then
        strTemp = "-" & Mid$(strTemp, 2, Len(strTemp) - 2)
    End If
    
    'find the decimal
    lDecimalPos = InStr(1, strTemp, ".")
    
    'if there is a decimal
    If lDecimalPos > 0 Then
        'get integer part
        strWhole = Left$(strTemp, lDecimalPos - 1)
        'get the fractional part
        strDecimal = Right$(strTemp, Len(strTemp) - lDecimalPos)
        If strDecimal = "" Then strDecimal = "0"
        'if optional money param is true
        If bMoney Then
            'handle >2 digit decimal
            If Len(strDecimal) > 2 Then
                strDecimal = CStr(CInt(Val("." & strDecimal) * 100))
            'handle <2 digit decimal
            ElseIf Len(strDecimal) < 2 Then
                strDecimal = Left(strDecimal & "00", 2)
            End If
        End If
    Else 'otherwise
        If bMoney Then
            strDecimal = "0"
        End If
        strWhole = strTemp
    End If
    
        
    vNumber = Val(strWhole)
    
    'handle negatives
    If vNumber < 0 Then
        NumberToWords = "negative"
        vNumber = Abs(vNumber)
    End If
    
    'if the number is as least 1
    If vNumber > 0 Then
    
        'get count of three digit number groups (log base 1000)
        lNumberGroupCount = Int(Log(CDbl(vNumber)) / Log(1000))
        
        'if the number has more that the "hundreds" group
        If lNumberGroupCount > 0 Then
            'get the hundres value of the current group
            dTemp = vNumber / (1000 ^ lNumberGroupCount)
            dTemp = Int(dTemp)
            
            'build the output by recursively calling this function and
            'getting the Group word from the array
            NumberToWords = Trim$(NumberToWords(dTemp)) & strNumberGroups(lNumberGroupCount)
            'NumberToWords = Trim$(NumberToWords)
            'Debug.Print dTemp
            
            'if the remainder is more than 0
            If vNumber - (dTemp * 1000 ^ lNumberGroupCount) > 0 Then
                   NumberToWords = NumberToWords & " " & NumberToWords(vNumber - (dTemp * 1000 ^ lNumberGroupCount))
            End If
        Else
        
            'if the number is at least 100
            If vNumber > 99 Then
            
                'get the number word for the hundreds digit
                NumberToWords = Trim$(NumberToWords & _
                   " " & strNumberWords(Int(vNumber / 100)) & strNumberHundred)
                
                'subtract from the number
                vNumber = vNumber Mod 100 '- 100 * Int(vNumber / 100)
            End If
        
            'if the remaining value is at least 20
            If vNumber > 19 Then
                
                'append the the number word for the 10's digit
                NumberToWords = Trim$(NumberToWords & strNumberTenWords(Int(vNumber / 10)))
                
                'subtract from the number
                vNumber = vNumber Mod 10 '- 10 * Int(vNumber / 10)
                
                'if the remainder is at least 1
                If vNumber > 0 Then
                    'append the the number word for the 1's digit
                    NumberToWords = Trim$(NumberToWords & strNumberWords(vNumber))
                End If
            Else ' otherwise (less than 20)
                'if the remainder is at least 1
                If vNumber > 0 Then
                    'append the number word for less than 20
                    NumberToWords = Trim$(NumberToWords & strNumberWords(vNumber))
                End If
            End If
        End If
    Else 'otherwise (less than 1 i.e. 0)
        NumberToWords = strNumberWords(0) '"zero"
    End If
    
    'if optional Money parameter is true
    If bMoney Then
        'format as money
        NumberToWords = Trim$(NumberToWords & " dollars and")
        NumberToWords = NumberToWords & " " & NumberToWords(strDecimal)
        NumberToWords = Trim$(NumberToWords & " cents")
    Else
        'if there is a decimal portion
        If strDecimal <> "" Then
            'append the word point
            NumberToWords = Trim$(NumberToWords & " point")
            'build the decimal portion
            For loop1 = 1 To Len(strDecimal)
                strChar = Mid$(strDecimal, loop1, 1)
                NumberToWords = NumberToWords & " " & strNumberWords(Val(strChar))
            Next 'loop1
        End If
    End If
End Function

