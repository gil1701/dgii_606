'Class Module: Validator

Function IsNumber(value As String) As Boolean
    IsNumber = IsNumeric(value)
End Function

Function IsUnderLength(value As String, maxLength As Integer, Optional orEqual As Boolean = False) As Boolean
    IsMaxLength = IIf(orEqual, Len(value) <= maxLength, Len(value) < maxLength)
End Function

Function IsAboveLength(value As String, minLength As Integer, Optional orEqual As Boolean = False) As Boolean
    IsAboveLength = IIf(orEqual, Len(value) >= minLength, Len(value) > minLength)
End Function

Function IsBetweenLength(value As String, minLength As Integer, maxLength As Integer, includeLimits As Boolean) As Boolean
    Dim length As Integer: length = Len(value)
    IsBetweenLength = IIf(orEqual, length >= minLength And length <= maxLength, length > minLength And length < maxLength)
End Function

Function IsEqualLength(value As String, length As Integer) As Boolean
    IsEqualLength = Len(value) = length
End Function

Function IsEmpty(value As String) As Boolean
    IsEmpty = Trim(value) = vbNullString
End Function

Function IsGreater(leftNumber As String, rightNumber As String, Optional orEqual As Boolean = False) As Boolean
    IsGreater = IIf(orEqual, Val(leftNumber) >= Val(rightNumber), Val(leftNumber) > Val(rightNumber))
End Function

Function IsBetween(value As String, minValue As String, maxValue As String, Optional includeLimits As Boolean = False) As Boolean
    IsBetween = IIf(includeLimits, Val(value) >= minValue And Val(value) <= maxValue, Val(value) > minValue And Val(value) < maxValue)
End Function

Function HasAny(arrayToScan() As Variant, value As Variant) As Boolean
    Dim has As Boolean: has = False
    For Each Item In arrayToScan
        If Item = value Then
            has = True
            Exit For
        End If
        Next Item
    HasAny = has
    End Function
    
Function MatchPattern(value As String, pattern As String) As Boolean
    Dim regex As New RegExp
    With regex
        .pattern = pattern
    MatchPattern = regex.Test(value)
    End With
    End Function
