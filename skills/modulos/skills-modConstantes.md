Public Const strNotEqualLengthErrorMessageFE As String = "Estructura de e-NCF no válido"
Public Const strNotEqualLengthErrorMessageModificadoFE As String = "Estructura de e-NCF Documento Modificado, no válido"
Public Const strNotNumericErrorMessage As String = "Debe ser un valor numérico"
Public Const strNotEqualLengthErrorMessage As String = "Debe tener una cantidad de caracteres: "
Public Const strMaxLengthErrorMessage As String = "Máxima cantidad de caracteres: "
Public Const strIsEmptyErrorMessage As String = "No puede estar vacío"
Public Const strNotValidSelection As String = "Debe ser uno de los valores predefinidos"
Public Const strNotMatchPattern As String = "No cumple con el formato: "
Public Const strGreaterOrEqualThanErrorMessage As String = "El valor debe ser mayor o igual a: "
Public Const strGreaterThanErrorMessage As String = "El valor debe ser mayor que: "
Public Const strLesserThanErrorMessage As String = "El valor debe ser menor o igual a: "
Public Const strNotBetweenErrorMessage As String = "El valor debe estar entre los valores: "
Public Const strNotValidDigitoVerificador As String = "Digito Verificador Incorrecto"
Public Const strNotValidNcfErrorMessage As String = "Serie del NCF Invalido"
Public Const strNotValidPeriodoNcfErrorMessage As String = "Serie del NCF no válida para el periodo del envío"
Public Const strNotValidFecha As String = "Fecha insertada invalida"
Public Const strEqualIdentification As String = "No puede ser la misma identificación del encabezado para el tipo de NCF"
Public Const strMustBeEqualIdentification As String = "Debe ser la misma identificacion del encabezado para el tipo de NCF"

Public Const strErrorSeparator As String = ". "
Public Const strRegexFecha As String = "(19[5-9][0-9]|20[0-9][0-9])(((01|03|05|0[7-8]|10|12)(0[1-9]|[1-2][0-9]|3[0-1]))|((04|06|09|11)(0[1-9]|[1-2][0-9]|30))|(02(0[1-9]|[1-2][0-9])))"
Public Const strRegexNcf As String = "((A|a|Q|q|P|p)[0-9]{8}((0[1-4])|(1[1-5]))[0-9]{8})|((B|b)((0[1-4])|(1[1-5])|17)[0-9]{8})|((E|e)((3[1-4])|(4[1-5])|47)[0-9]{10})"
Public Const strRegexPeriodo As String = "(200[7-9]|20[1-9][0-9])(0[1-9]|1[0-2])"

Public Const strLetraColumnaStatus As String = "AA"
Public Const strLetraColumnaUltimaEditable As String = "Z"
Public Const strLetraColumnaPrimeraEditable As String = "B"

Public Const strContrasena As String = "Kakata$01"

Public Const iFilaNumeroTitulos As Integer = 10
Public Const iFilaInicioDetalle = 12

Public Const iColumnaHeader As Integer = 3
Public Const iColumnaHeaderLineasError = 11
Public Const iColumnaHeaderItbisFacturado = 5
Public Const iColumnaHeaderItbisRetenido = 6
Public Const iColumnaHeaderRetencionRenta = 7
Public Const iFilaHeaderIdentificacion As Integer = 4
Public Const iFilaHeaderPeriodo As Integer = 5
Public Const iFilaHeaderRegistros As Integer = 6
Public Const iFilaHeaderTotalMontoFacturado As Integer = 7
Public Const iFilaHeaderRetencionRenta As Integer = 7
Public Const iFilaHeaderOthers = 7

Public Const iColumnaIdentificacion As Integer = 2
Public Const iColumnaTipoIdentificacion As Integer = 3
Public Const iColumnaTipoBienes As Integer = 4
Public Const iColumnaNcf As Integer = 5
Public Const iColumnaNcfModificado As Integer = 6
Public Const iColumnaFechaComprobante_one As Integer = 7
Public Const iColumnaFechaComprobante_two As Integer = 8
Public Const iColumnaFechaPago_one As Integer = 9
Public Const iColumnaFechaPago_two As Integer = 10
Public Const iColumnaServicios As Integer = 11
Public Const iColumnaBienes As Integer = 12
Public Const iColumnaMontoFacturado As Integer = 13
Public Const iColumnaItbisFacturado As Integer = 14
Public Const iColumnaItbisRetenido As Integer = 15
Public Const iColumnaProporcionItbis As Integer = 16
Public Const iColumnaItbisAgregado As Integer = 17
Public Const iColumnaItbisAdelantar As Integer = 18
Public Const iColumnaItbisPercibido As Integer = 19
Public Const iColumnaTipoRetencion As Integer = 20
Public Const iColumnaRetencionRenta As Integer = 21
Public Const iColumnaIsrPercibido As Integer = 22
Public Const iColumnaImpuestoSelectivoConsumo As Integer = 23
Public Const iColumnaOtrosImpuesto As Integer = 24
Public Const iColumnaMontoPropinaLegal As Integer = 25
Public Const iColumnaFormaDePago As Integer = 26
Public Const iColumnaStatus As Integer = 27

Public Const iPeriodoMinimoNcf As Long = 201805
Public Const iCantidadMaximaRegistro As Integer = 10000

Public Enum EnumTipoIdentificacion
    RNC = 1
    Cedula = 2
'   Pasaporte = 3
End Enum

Public Enum EnumTipoNCF
    RegistroUnicoDeIngresos = 12
    GastosMenores = 13
End Enum
