Public Sub GenerarArchivo()
'Variables de cabecera
    Dim strRNC As String
    Dim strREgistros As String
    Dim strMonto As String
    Dim strPeriodo As String
    Dim strHeader As String
    Dim strMontoRetRenta As String
    Dim strTipoRetencion As String
    
'Variables de control
    Dim iContador As Integer
    Dim strfileName As String
    
    Application.ScreenUpdating = False
                
    With Formato606

'Datos encabezado
        strRNC = Trim(.Cells(iFilaHeaderIdentificacion, iColumnaHeader))
        strPeriodo = Trim(.Cells(iFilaHeaderPeriodo, iColumnaHeader))
        strREgistros = Trim(.Cells(iFilaHeaderRegistros, iColumnaHeader))
        strMonto = Trim(.Cells(iFilaHeaderTotalMontoFacturado, iColumnaHeader))
        

'Creando nombre y ruta de archivo
        strfileName = ThisWorkbook.Path & "\DGII_F_606_" & strRNC & "_" & strPeriodo & ".TXT"
'Creando linea de encabezado
        If strPeriodo < 201501 Then
            strHeader = "606|" & strRNC & "|" & strPeriodo & "|" & strREgistros & "|" & strMonto
        Else
            strMontoRetRenta = Trim(.Cells(iFilaHeaderRetencionRenta, iColumnaHeaderRetencionRenta))
            strHeader = "606|" & strRNC & "|" & strPeriodo & "|" & strREgistros
        End If
        Close #1 'Cerrando archivo
        Open strfileName For Output As #1    'Abriendo archivo
        Print #1, strHeader  'Escribiendo encabezado
                    
'Definiendo detalle de archivo
        For iContador = iFilaInicioDetalle To getUltimaFila
            DoEvents
        strTipoRetencion = Trim(.Cells(iContador, iColumnaTipoRetencion))
        If Len(strTipoRetencion) > 0 Then
            strTipoRetencion = Mid(strTipoRetencion, 1, 2)
        End If
'Contruyendo detalle
            strDetalle = Trim(.Cells(iContador, iColumnaIdentificacion)) & "|" & _
                Trim(.Cells(iContador, iColumnaTipoIdentificacion)) & "|" & _
                Mid(Trim(.Cells(iContador, iColumnaTipoBienes)), 1, 2) & "|" & _
                Trim(.Cells(iContador, iColumnaNcf)) & "|" & _
                Trim(.Cells(iContador, iColumnaNcfModificado)) & "|" & _
                ConcatFecha_one(Trim(.Cells(iContador, iColumnaFechaComprobante_one)), Trim(.Cells(iContador, iColumnaFechaComprobante_two))) & "|" & _
                ConcatFecha_one(Trim(.Cells(iContador, iColumnaFechaPago_one)), Trim(.Cells(iContador, iColumnaFechaPago_two))) & "|" & _
                Trim(.Cells(iContador, iColumnaServicios)) & "|" & _
                Trim(.Cells(iContador, iColumnaBienes)) & "|" & _
                Trim(.Cells(iContador, iColumnaMontoFacturado)) & "|" & _
                Trim(.Cells(iContador, iColumnaItbisFacturado)) & "|" & _
                Trim(.Cells(iContador, iColumnaItbisRetenido)) & "|" & _
                Trim(.Cells(iContador, iColumnaProporcionItbis)) & "|" & _
                Trim(.Cells(iContador, iColumnaItbisAgregado)) & "|" & _
                Trim(.Cells(iContador, iColumnaItbisAdelantar)) & "|" & _
                Trim(.Cells(iContador, iColumnaItbisPercibido)) & "|" & _
                strTipoRetencion & "|" & _
                Trim(.Cells(iContador, iColumnaRetencionRenta)) & "|" & _
                Trim(.Cells(iContador, iColumnaIsrPercibido)) & "|" & _
                Trim(.Cells(iContador, iColumnaImpuestoSelectivoConsumo)) & "|" & _
                Trim(.Cells(iContador, iColumnaOtrosImpuesto)) & "|" & _
                Trim(.Cells(iContador, iColumnaMontoPropinaLegal)) & "|" & _
                Mid(Trim(.Cells(iContador, iColumnaFormaDePago)), 1, 2)

'Imprimiendo detalle
            If iContador = getUltimaFila Then
            Print #1, strDetalle;
            Else
            Print #1, strDetalle
            End If
            DoEvents
        Next iContador
        Close #1
    End With
    MsgBox "Archivo Generado Exitosamente en la Ruta de esta Hoja de Calculo" & Chr(13) & "Nombre de Archivo = " & strfileName, vbInformation, "Archivo Generado !"
    Application.ScreenUpdating = True
End Sub

Public Sub establecerValoresPorDefecto()
    With Formato606
        For iContador = 12 To getUltimaFila
'Colocando periodo en campo fecha de NCF
            If Trim(.Cells(iContador, iColumnaFechaComprobante_one)) = vbNullString Then
                .Cells(iContador, iColumnaFechaComprobante_one) = .Cells(iFilaHeaderPeriodo, iColumnaHeader)
            End If
'Colocando tipo de identificacion por defecto
            If Trim(.Cells(iContador, iColumnaTipoIdentificacion)) = vbNullString Then
                .Cells(iContador, iColumnaTipoIdentificacion) = EnumTipoIdentificacion.RNC
            End If
        Next iContador
    End With
End Sub

Public Function validarHeader() As Boolean
    Dim classValidador As New clsFormato606Validator
    Dim iTipoIdentificacion As Integer: iTipoIdentificacion = 1
    validarHeader = False
    
    With Formato606

'VALIDANDO RNC O CEDULA CONTRIBUYENTE
        Select Case Len(Trim(.Cells(4, 3)))
            Case 9
                iTipoIdentificacion = 1
            Case 11
                iTipoIdentificacion = 2
        End Select

        If Not classValidador.ValidarIdentificacion(Trim(.Cells(iFilaHeaderIdentificacion, iColumnaHeader)), iTipoIdentificacion) Then
            MsgBox "Cedula o RNC: " & classValidador.IdentificacionError, vbExclamation, "No Valido!"
            .Range("C4:C4").Select
            Exit Function
        End If

'VALIDANDO PERIODO
        If Not classValidador.ValidarPeriodo(Trim(.Cells(iFilaHeaderPeriodo, iColumnaHeader))) Then
            MsgBox "Periodo: " & classValidador.PeriodoError, vbExclamation, "No Valido !"
            .Range("C5:C5").Select
            Exit Function
        End If

'VALIDANDO CANTIDAD DE REGISTROS
        If Not classValidador.ValidarCantidadRegistros(Trim(.Cells(iFilaHeaderRegistros, iColumnaHeader))) Then
            MsgBox "Cantidad de Registros: " & classValidador.CantidadRegistrosError, vbExclamation, "No Valido !"
            .Range("C6:C6").Select
            Exit Function
        End If

'VALIDANDO MONTO FACTURADO
'        If Not classValidador.ValidarTotalMontoFacturado(Trim(.Cells(iFilaHeaderTotalMontoFacturado, iColumnaHeader))) Then
'            MsgBox "Total Monto Facturado: " & classValidador.TotalMontoFacturadoError, vbExclamation, "No Valido !"
'            .Range("C7:C7").Select
'            Exit Function
'        End If
    End With
    validarHeader = True
End Function

Public Sub liberarFilas()
    Dim strRango As String
    
    With Formato606
'Formatear Hoja
        .Unprotect (strContrasena)
        strRango = strLetraColumnaPrimeraEditable & iFilaInicioDetalle & ":" & strLetraColumnaUltimaEditable & getUltimaFila
        Range(strRango).Locked = False
        With Range(strRango).Interior
            .ColorIndex = Default
            .pattern = xlSolid
        End With
        If getUltimaFila - iFilaInicioDetalle + 1 < iCantidadMaximaRegistro Then
            strRango = strLetraColumnaPrimeraEditable & (getUltimaFila + 1) & ":" & strLetraColumnaStatus & getUltimaFilaNoEditable
            Range(strRango).ClearContents
            strRango = strLetraColumnaPrimeraEditable & (getUltimaFila + 1) & ":" & strLetraColumnaUltimaEditable & getUltimaFilaNoEditable
            With Range(strRango).Interior
                .ColorIndex = 48
                .pattern = xlSolid
            End With
            Range(strRango).Locked = True
        End If
        Range(strLetraColumnaPrimeraEditable & "11:" & strLetraColumnaUltimaEditable & "11").Locked = True
        Range("B12:B12").Select
        
'Configurar Periodos (Detalle)
        ValidationListas "G12:G10011", False
        ValidationListas "I12:I10011", False
        .Protect strContrasena
    End With
End Sub

Public Function validarDetalle() As Boolean
'Variables de control
    Dim iContador As Long
    Dim classValidador As New clsFormato606Validator
    Dim boolHayErrores As Boolean: boolHayErrores = False
                    
'Variable para mensajes de error
    Dim strMsgErrorGeneral As String
    
    Application.ScreenUpdating = False
    With Formato606
        .Unprotect (strContrasena)
        For iContador = iFilaInicioDetalle To getUltimaFila
            strMsgErrorGeneral = ""

'*********** VALIDANDO IDENTIFICACION ***************
        If Len(.Cells(iContador, iColumnaIdentificacion)) > 9 Then
            .Cells(iContador, iColumnaTipoIdentificacion) = EnumTipoIdentificacion.Cedula
        Else
            .Cells(iContador, iColumnaTipoIdentificacion) = EnumTipoIdentificacion.RNC
        End If
        If Not classValidador.ValidarIdentificacion(Trim(CStr(.Cells(iContador, iColumnaIdentificacion))), Val(.Cells(iContador, iColumnaTipoIdentificacion)), Trim(CStr(.Cells(iFilaHeaderIdentificacion, iColumnaHeader))), ObtenerTipoNcf(CStr(.Cells(iContador, iColumnaNcf)))) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaIdentificacion) & " - " & classValidador.IdentificacionError
            boolHayErrores = True
        End If
'*********** VALIDANDO TIPO DE IDENTIFICACION *******
        If Not classValidador.ValidarTipoIdentificacion(CStr(.Cells(iContador, iColumnaTipoIdentificacion))) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaTipoIdentificacion) & " - " & classValidador.TipoIdentificacionError
            boolHayErrores = True
        End If
'*********** VALIDANDO TIPO DE BIENES ***************
        If Not classValidador.ValidarGenericLista_one(CStr(.Cells(iContador, iColumnaTipoBienes))) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaTipoBienes) & " - " & classValidador.GenericLista_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO NCF **************************
        If Not classValidador.ValidarNcf(CStr(.Cells(iContador, iColumnaNcf)), CLng(.Cells(iFilaHeaderPeriodo, iColumnaHeader))) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaNcf) & " - " & classValidador.NcfError
            boolHayErrores = True
        End If
'*********** VALIDANDO NCF MODIFICADO ***************
        If Not classValidador.ValidarNcfModiFicado(CStr(.Cells(iContador, iColumnaNcfModificado)), CLng(.Cells(iFilaHeaderPeriodo, iColumnaHeader)), True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaNcfModificado) & " - " & classValidador.NcfError
            boolHayErrores = True
        End If
'*********** VALIDANDO FECHA COMPROBANTE ************
        If Not classValidador.ValidarGeneric_two(ConcatFecha_one(CStr(.Cells(iContador, iColumnaFechaComprobante_one)), CStr(.Cells(iContador, iColumnaFechaComprobante_two))), .Cells(iFilaHeaderPeriodo, iColumnaHeader)) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaFechaComprobante_one) & " - " & classValidador.Generic_twoError
            boolHayErrores = True
        End If
'*********** VALIDANDO FECHA PAGO *******************
        If Not classValidador.ValidarGeneric_two(ConcatFecha_one(CStr(.Cells(iContador, iColumnaFechaPago_one)), CStr(.Cells(iContador, iColumnaFechaPago_two))), .Cells(iFilaHeaderPeriodo, iColumnaHeader), True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaFechaPago_one) & " - " & classValidador.Generic_twoError
            boolHayErrores = True
        End If
'*********** VALIDANDO SERVICIOS ********************
        'If Val(.Cells(iContador, iColumnaServicios)) = 0 Then
        '    .Cells(iContador, iColumnaServicios) = ""
        'End If
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaServicios)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaServicios) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO BIENES **********************
        'If Val(.Cells(iContador, iColumnaBienes)) = 0 Then
        '    .Cells(iContador, iColumnaBienes) = ""
        'End If
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaBienes)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaBienes) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO MONTO FACTURADO *************
        .Cells(iContador, iColumnaMontoFacturado) = Val(.Cells(iContador, iColumnaServicios)) + Val(.Cells(iContador, iColumnaBienes))
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaMontoFacturado))) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaMontoFacturado) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO ITBIS FACTURADO *************
       ' If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaItbisFacturado))) Then
       '     strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaItbisFacturado) & " - " & classValidador.Generic_oneError
       '     boolHayErrores = True
       ' End If
'*********** VALIDANDO ITBIS RETENIDO **************
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaItbisRetenido)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaItbisRetenido) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO PROPORCION ITBIS ************
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaProporcionItbis)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaProporcionItbis) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO ITBIS AGREGADO **************
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaItbisAgregado)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaItbisAgregado) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO ITBIS POR ADELANTAR *********
        .Cells(iContador, iColumnaItbisAdelantar) = Val(.Cells(iContador, iColumnaItbisFacturado)) - Val(.Cells(iContador, iColumnaItbisAgregado))
        'If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaItbisAdelantar))) Then
        '    strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaItbisAdelantar) & " - " & classValidador.Generic_oneError
        '    boolHayErrores = True
        'End If
'*********** VALIDANDO ITBIS PERCIBIDO *************
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaItbisPercibido)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaItbisPercibido) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO TIPO DE RETENCION ***********
        If Not classValidador.ValidarGenericLista_one(CStr(.Cells(iContador, iColumnaTipoRetencion)), True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaTipoRetencion) & " - " & classValidador.GenericLista_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO RETENCION RENTA *************
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaRetencionRenta)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaRetencionRenta) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO ISR PERCIBIDO ***************
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaIsrPercibido)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaIsrPercibido) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO IMPUESTO SELECTIVO **********
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaImpuestoSelectivoConsumo)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaImpuestoSelectivoConsumo) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO OTROS IMPUESTOS ************
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaOtrosImpuesto)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaOtrosImpuesto) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO MONTO PROPINA LEGAL ********
        If Not classValidador.ValidarGeneric_one(CStr(.Cells(iContador, iColumnaMontoPropinaLegal)), True, 0, True) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaMontoPropinaLegal) & " - " & classValidador.Generic_oneError
            boolHayErrores = True
        End If
'*********** VALIDANDO FORMA DE PAGO **************
        If Not classValidador.ValidarGenericLista_one(CStr(.Cells(iContador, iColumnaFormaDePago))) Then
            strMsgErrorGeneral = strMsgErrorGeneral & .Cells(iFilaNumeroTitulos, iColumnaFormaDePago) & " - " & classValidador.GenericLista_oneError
            boolHayErrores = True
        End If
        .Cells(iContador, iColumnaStatus) = strMsgErrorGeneral
        Next iContador
        .Protect (strContrasena)
        Application.ScreenUpdating = True
    End With
    validarDetalle = Not boolHayErrores
End Function

Public Sub CalcularMontoTotal()
    Dim iContador As Long
    Dim strTipoNCF As String * 2
    Dim cTotalMonto As Currency
    Dim cTotalItbis As Currency
    
'Variables tipo arreglos
    Dim strTIPOC(1 To 7) As String * 2
                    
'Tipo  Comprobante
'   strTIPOC(1) = "01"  'Credito fiscal
'   strTIPOC(2) = "03"  'Nota debito
'   strTIPOC(3) = "02"  'Consumidor final
    strTIPOC(3) = "04"  'Nota credito
'   strTIPOC(4) = "11"  'Proveedores informales
'   strTIPOC(5) = "13"  'Gastos menores
'   strTIPOC(6) = "14"  'Empresas regimenes especiales
'   strTIPOC(6) = "12"  'Registro unico de ingreso
'   strTIPOC(7) = "15"  'Empresas gubernamentales
    
    With Formato606
        .Unprotect (strContrasena)
        For iContador = iFilaInicioDetalle To getUltimaFila
'Calculando monto total
            strTipoNCF = ObtenerTipoNcf(.Cells(iContador, iColumnaNcf))
            If strMsgMonto = "" Then
                If strTipoNCF = "04" Then
                    cTotalITBIsFact = cTotalITBIsFact - CCur(.Cells(iContador, iColumnaItbisFacturado))
                    cTotalITBIsRet = cTotalITBIsRet - CCur(.Cells(iContador, iColumnaItbisRetenido))
                    cTotalMonto = cTotalMonto - CCur(.Cells(iContador, iColumnaMontoFacturado))
                    cTotalRetRenta = cTotalRetRenta - CCur(.Cells(iContador, iColumnaRetencionRenta))
                Else
                    cTotalITBIsFact = cTotalITBIsFact + CCur(.Cells(iContador, iColumnaItbisFacturado))
                    cTotalITBIsRet = cTotalITBIsRet + CCur(.Cells(iContador, iColumnaItbisRetenido))
                    cTotalMonto = cTotalMonto + CCur(.Cells(iContador, iColumnaMontoFacturado))
                    cTotalRetRenta = cTotalRetRenta + CCur(.Cells(iContador, iColumnaRetencionRenta))
                End If
            End If
        Next iContador
'Evaluando monto total
        .Cells(iFilaHeaderTotalMontoFacturado, iColumnaHeader) = cTotalMonto
        .Cells(iFilaHeaderOthers, iColumnaHeaderItbisFacturado) = cTotalITBIsFact
        .Cells(iFilaHeaderOthers, iColumnaHeaderItbisRetenido) = cTotalITBIsRet
        .Cells(iFilaHeaderOthers, iColumnaHeaderRetencionRenta) = cTotalRetRenta
    End With
End Sub

Public Function getTotalErrores() As Long
    Dim iContador As Long
    Dim iTotalErrores As Integer: iTotalErrores = 0
    With Formato606
        For iContador = iFilaInicioDetalle To getUltimaFila
'Sumando total de errores
            If .Cells(iContador, iColumnaStatus) <> "" Then
                iTotalErrores = iTotalErrores + 1
            End If
        Next iContador
    End With
    getTotalErrores = iTotalErrores
End Function
    

