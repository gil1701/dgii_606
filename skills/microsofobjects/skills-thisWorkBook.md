
Private Sub Workbook_Open()
    Range("C4:C4").Select
    Call QuitarFocoBotones
    Call SplashDgii
    'Cambiando configuracion regional
    #If VBA7 And Win64 Then
        Call SetLocaleInfo64(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ".")
    #Else
        Call SetLocaleInfo32(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ".")
    #End If
    'Configurar Periodo (Datos Generales)
    ValidationListas "C5", True
    'Configurar Periodos (Detalle)
    ValidationListas "G12:G10011", True
    ValidationListas "I12:I10011", True
End Sub

Public Sub SplashDgii()
    With Formato606
        .PctInicio.Visible = True
        DoEvents
        .ImgLogo.Visible = True
        .Label1.Visible = True
        .Label2.Visible = True
        .Label3.Visible = True
        .Label3.Caption = "Todos los Derechos Reservados DGII " & Str(Year(Date)) & " ©"
        DoEvents
        Application.Wait Now + TimeValue("00:00:02") 'Intervalo de tiempo de muestra
        DoEvents
        .PctInicio.Visible = False
        .ImgLogo.Visible = False
        .Label1.Visible = False
        .Label2.Visible = False
        .Label3.Visible = False
        DoEvents
    End With
End Sub
