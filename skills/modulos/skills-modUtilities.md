Function ArrayToString(arrayToScan() As String) As String
ArrayToString = Join(arrayToScan, ", ")
End Function

Function GenDV_Para_Republica_Dominicana(rif As String) As Integer
        Dim Numero_Base As String
        Dim A As Byte
        Dim Suma As Integer
        Dim Division As Double
        Dim Resta As Integer
        Dim Re
        
        Suma = 0
        Division = 0
        Resta = 0
        If Len(rif) = 8 Then
'If Rs!RRC_TIPO_PERSONA = PersonaJuridica Then
'Si entra aqui es porque el tipo de persona
'es Juridica, por lo tanto se calcula el digito
'para un RNC
            Numero_Base = "79865432"
            For A = 1 To 8
                DoEvents
                Suma = Suma + (Mid(rif, A, 1) * Mid(Numero_Base, A, 1))
                DoEvents
                Next A
                Division = Suma / 11
                Resta = Suma - (Int(Division) * 11)
                If Resta = 0 Then
                    GenDV_Para_Republica_Dominicana = 2
                ElseIf Resta = 1 Then
                    GenDV_Para_Republica_Dominicana = 1
                Else
                    GenDV_Para_Republica_Dominicana = 11 - Resta
                End If
            ElseIf Len(rif) = 10 Then
'ElseIf Rs!RRC_TIPO_PERSONA = PersonaFisica Then
'Si entra aqui es porque el tipo de persona
'es Juridica, por lo tanto se calcula el digito
'para un RNC
                rif = Format(rif, "0000000000")
                Numero_Base = "1212121212"
                For A = 1 To 10
                    DoEvents
                    Resta = Mid(rif, A, 1) * Mid(Numero_Base, A, 1)
                    Suma = Suma + Mid(Resta, 1, 1) + IIf(Resta > 9, Mid(Resta, 2, 1), 0)
                    DoEvents
                    Next A
                    Division = CInt((Suma / 10)) * 10
                    If Division < Suma Then Division = Division + 10
                    GenDV_Para_Republica_Dominicana = Division - Suma
                Else
                    GenDV_Para_Republica_Dominicana = 0
                End If
            End Function

Function ObtenerTipoNcf(ncf As String) As String
    Select Case Len(ncf)
        Case 11
        ObtenerTipoNcf = Mid(ncf, 2, 2)
        Case 19
        ObtenerTipoNcf = Mid(ncf, 10, 2)
        Case Else
        ObtenerTipoNcf = ""
    End Select
End Function

Function ConcatFecha_one(yearMonth As String, day As String) As String
    ConcatFecha_one = yearMonth & Format$(day, "00")
End Function

Public Sub QuitarFocoBotones()
    Dim nombres As Variant, n As Variant
    nombres = Array("cmdValidar", "cmdGenerarArchivo", "cmdDataEntry", "cmdCancelar", "CmdAyuda")
    On Error Resume Next
    For Each n In nombres
        Formato606.OLEObjects(CStr(n)).Object.TakeFocusOnClick = False
    Next n
    On Error GoTo 0
End Sub
