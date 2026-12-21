Public PeriodoError As String
Public CantidadRegistrosError As String
Public TotalMontoFacturadoError As String
Public IdentificacionError As String
Public TipoIdentificacionError As String
Public NcfError As String
Public FechaComprobanteError As String
Public FechaPagoError As String
Public ServiciosError As String
Public Generic_oneError As String
Public Generic_twoError As String
Public GenericLista_oneError As String

'Private Enum EnumTipoIngreso
'[Ingresos por Operaciones] = 1
'[Ingresos Financieros] = 2
'[Ingresos Extraordinarios] = 3
'[Ingresos por Arrendamientos] = 4
'[Ingresos por Venta de Activo Depreciable] = 5
'[Otros Ingresos] = 6
'End Enum

Function ValidarPeriodo(campo As String) As Boolean
    PeriodoError = ""
    Dim validator As New clsValidator
    ValidarPeriodo = False
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        PeriodoError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si es numerico
    If Not validator.IsNumber(campo) Then
        PeriodoError = strNotNumericErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar valor minimo
    If Not validator.IsGreater(campo, 201805, True) Then
        PeriodoError = strGreaterOrEqualThanErrorMessage & "201805"
        Exit Function
    End If
'Validar el formato con un regular expression para el formato establecido
    If Not validator.MatchPattern(campo, strRegexPeriodo) Then
        PeriodoError = strNotMatchPattern & "AAAAMM" & strErrorSeparator
        Exit Function
    End If
    ValidarPeriodo = True
End Function

Function ValidarCantidadRegistros(campo As String) As Boolean
    CantidadRegistrosError = ""
    Dim validator As New clsValidator
    ValidarCantidadRegistros = False
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        CantidadRegistrosError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si es numerico
    If Not validator.IsNumber(campo) Then
        CantidadRegistrosError = strNotNumericErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validando cantidad de permitida
    If Not validator.IsBetween(campo, "1", CStr(iCantidadMaximaRegistro), True) Then
        CantidadRegistrosError = strNotBetweenErrorMessage & "1 y " & iCantidadMaximaRegistro & strErrorSeparator
        Exit Function
    End If
    ValidarCantidadRegistros = True
End Function

Function ValidarTotalMontoFacturado(campo As String) As Boolean
    TotalMontoFacturadoError = ""
    Dim validator As New clsValidator
    ValidarTotalMontoFacturado = False
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        TotalMontoFacturadoError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si es numerico
    If Not validator.IsNumber(campo) Then
        TotalMontoFacturadoError = strNotNumericErrorMessage & strErrorSeparator
        Exit Function
    End If
    ValidarTotalMontoFacturado = True
End Function

Function ValidarIdentificacion(campo As String, tipoIdentificacion As Integer, Optional identificacionHeader As String = "", Optional tipoNcf As String = "") As Boolean
    IdentificacionError = ""
    Dim validator As New clsValidator
    ValidarIdentificacion = False
    
    Dim longitudValida As Integer: longitudValida = 0
    Dim strRNCCedsinD As String: strRNCCedsinD = ""
    Dim digitoVerificador As Integer: digitoVerificador = -1
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        IdentificacionError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If

'Validar si es Pasaporte
'    If tipoIdentificacion = EnumTipoIdentificacion.Pasaporte Then
'        ValidarIdentificacion = True
'        Exit Function
'    End If

'Validar si es numerico
    If Not validator.IsNumber(campo) Then
        IdentificacionError = strNotNumericErrorMessage & strErrorSeparator
        Exit Function
    End If

'Verificar si es un tipo de identificacion valido
    Select Case tipoIdentificacion
        Case RNC
            longitudValida = 9
            strRNCCedsinD = Mid(campo, 1, 8)
            digitoVerificador = Val(Mid(campo, 9, 1))
        Case Cedula
            longitudValida = 11
            strRNCCedsinD = Mid(campo, 1, 10)
            digitoVerificador = Val(Mid(campo, 11, 1))
        Case Else
            IdentificacionError = strNotValidSelection & strErrorSeparator
            Exit Function
    End Select

'Validar la longitud
    If Not validator.IsEqualLength(campo, longitudValida) Then
        IdentificacionError = strNotEqualLengthErrorMessage & longitudValida & strErrorSeparator
        Exit Function
    End If
'Validar si no es el mismo que el general
    If tipoNcf = "13" Then
        If campo <> identificacionHeader Then
            IdentificacionError = strMustBeEqualIdentification & strErrorSeparator
            Exit Function
        End If
    'Else
     '   If campo = identificacionHeader Then
      '      IdentificacionError = strEqualIdentification & strErrorSeparator
      '      Exit Function
      '  End If
    End If
    ValidarIdentificacion = True
End Function

Function ValidarTipoIdentificacion(campo As String) As Boolean
    TipoIdentificacionError = ""
    Dim validator As New clsValidator
    ValidarTipoIdentificacion = False
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        TipoIdentificacionError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si es numerico
    If Not validator.IsNumber(campo) Then
        TipoIdentificacionError = strNotNumericErrorMessage & strErrorSeparator
        Exit Function
    End If
'Verificar si es un tipo de identificacion valido
    Select Case CInt(campo)
    Case RNC To Cedula
    Case Else
        TipoIdentificacionError = strNotValidSelection & strErrorSeparator
        Exit Function
    End Select
    ValidarTipoIdentificacion = True
End Function

Function ValidarNcf(campo As String, periodo As Long, Optional opcional As Boolean = False) As Boolean
    NcfError = ""
    Dim validator As New clsValidator
    ValidarNcf = False
    Dim Encf As String
    'Encf = Mid(campo, 1, 1)
    Encf = IIf(Not Mid(campo, 1, 1) = "", Mid(campo, 1, 1), "")
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        If opcional Then
            ValidarNcf = True
            Exit Function
        End If
        NcfError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If


If Not Encf = "E" Or Encf = "e" Then
'Validar la longitud
    If Not validator.IsEqualLength(campo, 11) And Not validator.IsEqualLength(campo, 19) Then
        NcfError = strNotEqualLengthErrorMessage & "11,19 o 13" & strErrorSeparator
        Exit Function
    End If
Else

    If Not validator.IsEqualLength(campo, 13) Then
      NcfError = strNotEqualLengthErrorMessageFE & " " & strErrorSeparator
        Exit Function
        
    End If
    
  End If
    
'Validar el formato con un regular expression
    If Not validator.MatchPattern(campo, strRegexNcf) Then
        NcfError = strNotValidNcfErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si el periodo es valido
'    If LCase(Left(campo, 1)) = "b" And periodo < iPeriodoMinimoNcf Then
'        NcfError = strNotValidPeriodoNcfErrorMessage & strErrorSeparator
'        Exit Function
'    End If
    ValidarNcf = True
End Function


Function ValidarNcfModiFicado(campo As String, periodo As Long, Optional opcional As Boolean = False) As Boolean
    NcfError = ""
    Dim validator As New clsValidator
    ValidarNcfModiFicado = False
    Dim Encf As String
    'Encf = Mid(campo, 1, 1)
    Encf = IIf(Not Mid(campo, 1, 1) = "", Mid(campo, 1, 1), "")
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        If opcional Then
            ValidarNcfModiFicado = True
            Exit Function
        End If
        NcfError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If


If Not Encf = "E" Or Encf = "e" Then
'Validar la longitud
    If Not validator.IsEqualLength(campo, 11) And Not validator.IsEqualLength(campo, 19) Then
        NcfError = strNotEqualLengthErrorMessage & "11,19 o 13" & strErrorSeparator
        Exit Function
    End If
Else

    If Not validator.IsEqualLength(campo, 13) Then
      NcfError = strNotEqualLengthErrorMessageModificadoFE & " " & strErrorSeparator
        Exit Function
        
    End If
    
  End If
    
'Validar el formato con un regular expression
    If Not validator.MatchPattern(campo, strRegexNcf) Then
        NcfError = strNotValidNcfErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si el periodo es valido
'    If LCase(Left(campo, 1)) = "b" And periodo < iPeriodoMinimoNcf Then
'        NcfError = strNotValidPeriodoNcfErrorMessage & strErrorSeparator
'        Exit Function
'    End If
    ValidarNcfModiFicado = True
End Function
'Aqui Apuntan los siguientes campos: Servicios, Bienes, Monto Facturado,
'Itbis Facturado, Itbis Retenido, Proporcion Itbis, Itbis Agregado al Costo,
'Itbis por adelantar, itbis percibido en compras
Function ValidarGeneric_one(campo As String, Optional opcional As Boolean = False, Optional minValue As Long = 0, Optional orEqual As Boolean = False) As Boolean
    Generic_oneError = ""
    Dim validator As New clsValidator
    ValidarGeneric_one = False
'Verificar si esta vacio
    If validator.IsEmpty(campo) Then
        If opcional Then
            ValidarGeneric_one = True
            Exit Function
        End If
        Generic_oneError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si es numerico
    If Not validator.IsNumber(campo) Then
        Generic_oneError = strNotNumericErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar valor minimo
    If Not validator.IsGreater(campo, CStr(minValue), orEqual) Then
        Generic_oneError = strGreaterThanErrorMessage & "0" & strErrorSeparator
        Exit Function
    End If
    ValidarGeneric_one = True
End Function

Function ValidarGeneric_two(campo As String, periodo As String, Optional opcional As Boolean = False) As Boolean
    Generic_twoError = ""
    Dim validator As New clsValidator
    ValidarGeneric_two = False
    
'Verificar si esta vacio
    If validator.IsEmpty(campo) Then
        If opcional Then
            ValidarGeneric_two = True
            Exit Function
        End If
        Generic_twoError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If

'Validar la longitud
    If Not validator.IsEqualLength(campo, 8) Then
        Generic_twoError = strNotEqualLengthErrorMessage & "8" & strErrorSeparator
        Exit Function
    End If

'Validar si es numerico
    If Not validator.IsNumber(campo) Then
        Generic_twoError = strNotNumericErrorMessage & strErrorSeparator
        Exit Function
    End If
    
'Validar el formato con un regular expression para el formato AAAAMMDD
    If Not validator.MatchPattern(campo, strRegexFecha) Then
        Generic_twoError = strNotMatchPattern & "AAAAMMDD" & " o " & strNotValidFecha & strErrorSeparator
        Exit Function
    End If
'Validar si es menor que el periodo
'    If validator.IsGreater(campo, periodo) Then
'        FechaComprobanteError = strLesserThanErrorMessage & "el periodo (" & periodo & ")" & strErrorSeparator
'        Exit Function
'    End If
    ValidarGeneric_two = True
End Function

'Aqui Apuntan los siguientes campos: Tipos de Bienes, Tipo de Retencion
Function ValidarGenericLista_one(campo As String, Optional opcional As Boolean = False) As Boolean
    GenericLista_oneError = ""
    Dim validator As New clsValidator
    ValidarGenericLista_one = False
    
'Validar si no esta vacio
    If validator.IsEmpty(campo) Then
        If opcional Then
            ValidarGenericLista_one = True
            Exit Function
        End If
        GenericLista_oneError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If
'Validar si es una opcion valida
    If Not validator.IsNumber(Mid(campo, 1, 2)) Then
        GenericLista_oneError = strIsEmptyErrorMessage & strErrorSeparator
        Exit Function
    End If
    ValidarGenericLista_one = True
End Function
