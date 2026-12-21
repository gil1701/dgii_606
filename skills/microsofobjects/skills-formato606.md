Dim iTotalErrores As Integer
Dim glError As Boolean
Dim glPrimera As Boolean

Public Sub ReiniciarFormato()
'Formato de RNC/CEDULA
    Range("B12:B10011").Select
    Selection.NumberFormat = "@"
'Configurar Periodos (Detalle)
    ValidationListas "G12:G10011", False
    ValidationListas "I12:I10011", False
'Formato Columnas de Valores
    Range("K12:N10011").Select
    Selection.NumberFormat = "#,##0.00"
'Formato Columnas de ncf
    Range("E12:F10011").Select
    Selection.NumberFormat = "General"
    
    Range("B12:B12").Select
End Sub

Private Sub CmdAyuda_Click()
    FrmAyuda.Show vbModal
End Sub

Private Sub cmdCancelar_Click()
    Dim iColumn As Integer
    glError = False
        If MsgBox("Esta seguro que Desea Cancelar ?  La informacion Registrada sera Borrada !!! " _
    , vbYesNo + vbQuestion, "Cancelar Entrada de Datos") = vbNo Then
        Exit Sub
    End If
        Formato606.Unprotect (strContrasena)
        With Formato606
            .Cells(iFilaHeaderIdentificacion, iColumnaHeader) = ""
            .Cells(iFilaHeaderPeriodo, iColumnaHeader) = ""
            .Cells(iFilaHeaderRegistros, iColumnaHeader) = 0
            '.Cells(iFilaHeaderTotalMontoFacturado, iColumnaHeader) = 0
            '.Cells(7, 4) = 0
            '.Cells(7, 5) = 0
            '.Cells(7, 6) = 0
            '.Cells(7, 7) = 0
            .Cells(7, 11) = 0
            '.Cells(8, 4) = ""
        End With
        strRango = strLetraColumnaPrimeraEditable & iFilaInicioDetalle & ":" & strLetraColumnaUltimaEditable & getUltimaFilaNoEditable
        With Range(strRango).Interior
            .ColorIndex = 48
            .pattern = xlSolid
        End With
        strRango = strLetraColumnaPrimeraEditable & iFilaInicioDetalle & ":" & strLetraColumnaStatus & getUltimaFilaNoEditable
        With Range(strRango)
            .ClearContents
            .Locked = True
        End With
        iTotalErrores = 0
'       glPrimera = False
        
'Reiniciando formato original de la hoja
        Call ReiniciarFormato
        
        Range("C4:C4").Select
        Formato606.Protect (strContrasena)
End Sub

Private Sub cmdDataEntry_Click()
    If Not validarHeader Then
        Exit Sub
    End If
    liberarFilas
    establecerValoresPorDefecto
End Sub

Private Sub cmdGenerarArchivo_Click()
    If Not validarHeader Then
        MsgBox "NO SE PUEDE GENERAR EL ARCHIVO DE TEXTO." + vbCrLf + _
        "VERIFIQUE LOS ERRORES E INTENTE NUEVAMENTE.", vbExclamation, "ERROR EN ARCHIVO"
        Exit Sub
    End If
    liberarFilas
    establecerValoresPorDefecto
    boolDetalleValidado = validarDetalle
    iTotalErrores = getTotalErrores
    With Formato606
        .Unprotect (strContrasena)
        .Cells(iFilaHeaderOthers, iColumnaHeaderLineasError) = iTotalErrores
        .Protect (strContrasena)
    End With
    If iTotalErrores > 0 Then
        MsgBox "EL ARCHIVO CONTIENE  (" & iTotalErrores & ")  ERRORES."
    End If
    If Not boolDetalleValidado Then
        MsgBox "NO SE PUEDE GENERAR EL ARCHIVO DE TEXTO." + vbCrLf + _
        "VERIFIQUE LOS ERRORES E INTENTE NUEVAMENTE.", vbExclamation, "ERROR EN ARCHIVO"
        Exit Sub
    End If
    'CalcularMontoTotal
    GenerarArchivo
End Sub

Private Sub cmdValidar_Click()
    Dim iTotalErrores As Long: iTotalErrores = 0
    Dim boolDetalleValidado As Boolean: boolDetalleValidad = False
    If Not validarHeader Then
        Exit Sub
    End If
    liberarFilas
    establecerValoresPorDefecto
    boolDetalleValidado = validarDetalle
    iTotalErrores = getTotalErrores
    With Formato606
        .Unprotect (strContrasena)
        .Cells(iFilaHeaderOthers, iColumnaHeaderLineasError) = iTotalErrores
        .Protect (strContrasena)
    End With
    If iTotalErrores > 0 Then
        MsgBox "EL ARCHIVO CONTIENE  (" & iTotalErrores & ")  ERRORES."
    End If
    If Not boolDetalleValidado Then
        Exit Sub
    End If
    'CalcularMontoTotal
End Sub
                                Public Sub validacion_global()
                                    Dim iIndex As Integer
                                    Dim iContador As Integer
                                    Dim iLen As Integer
                                    Dim strGlobal As String
                                    Dim strRepeticiones As String
                                    
                                    iTotalErrores = 0
                                    With Formato606
                                        .Unprotect "Kakata$01"
                                        
                                        For iContador = 12 To (.Cells(6, 3) + 11)
                                            strGlobal = ""
                                            strRepeticiones = ""
                                            .Cells(iContador, 15) = ""
                                            For iIndex = 12 To (.Cells(6, 3) + 11)
                                                If iIndex <> iContador Then
                                                    If Trim(.Cells(iContador, 5)) = Trim(.Cells(iIndex, 5)) Then  '''Igual NCF
                                                        If Trim(.Cells(iContador, 2)) = Trim(.Cells(iIndex, 2)) Then  '''Igual RNC
                                                            strRepeticiones = strRepeticiones & (iIndex - 11) & ","
                                                        End If
                                                    End If
                                                End If
                                                Next iIndex
                                                If strRepeticiones <> "" Then
                                                    strGlobal = "*** Numero de NCF Repetido, en Fila(s) " & strRepeticiones
                                                    iTotalErrores = iTotalErrores + 1
                                                    .Cells(iContador, 15) = strGlobal
                                                End If
                                                Next iContador
                                                .Cells(7, 11) = iTotalErrores
                                                If iTotalErrores > 0 Then
                                                    glError = True
                                                Else
                                                    glError = False
                                                End If
                                                .Protect "Kakata$01"
                                            End With
                                        End Sub
                                        


