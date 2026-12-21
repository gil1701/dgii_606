Function getUltimaFila() As Integer
    With Formato606
        getUltimaFila = Val(.Cells(iFilaHeaderRegistros, iColumnaHeader)) + iFilaInicioDetalle - 1
    End With
End Function

Function getUltimaFilaNoEditable() As Integer
    With Formato606
        getUltimaFilaNoEditable = iFilaInicioDetalle + iCantidadMaximaRegistro - 1
    End With
End Function

Function getPeriodo() As Long
    With Formato606
        getPeriodo = CLng(Val(.Cells(iFilaHeaderPeriodo, iColumnaHeader)))
    End With
End Function
