Attribute VB_Name = "SimuladorPrestamos"
Option Explicit

Private Const HOJA As String = "F. FINANCIERAS MACRO"
Private Const FILA_INICIO As Long = 11
Private Const PLAZO_MAXIMO As Long = 120   ' La tabla usa las filas 11 a 130

Private Function H() As Object
    Set H = ThisWorkbook.Worksheets(HOJA)
End Function

' Revisa monto (C2), tasa mensual (C4) y plazo en meses (C6)
Private Function DatosValidos() As Boolean
    DatosValidos = False
    If Not IsNumeric(H.Range("C2").Value) Or Not IsNumeric(H.Range("C4").Value) Or Not IsNumeric(H.Range("C6").Value) Then
        MsgBox "Monto, tasa y plazo deben ser valores numéricos.", vbExclamation
    ElseIf H.Range("C2").Value <= 0 Or H.Range("C4").Value <= 0 Or H.Range("C6").Value < 1 Then
        MsgBox "Escribe un monto, una tasa y un plazo mayores que cero.", vbExclamation
    ElseIf H.Range("C6").Value > PLAZO_MAXIMO Or H.Range("C6").Value <> Int(H.Range("C6").Value) Then
        MsgBox "El plazo debe ser un número entero de 1 a " & PLAZO_MAXIMO & " meses.", vbExclamation
    Else
        DatosValidos = True
    End If
End Function

Private Function Cuota(ByVal monto As Double, ByVal tasa As Double, ByVal meses As Long) As Double
    Cuota = monto * tasa / (1 - (1 + tasa) ^ (-meses))
End Function

Sub CalcularCuota()
    If Not DatosValidos() Then Exit Sub
    H.Range("C8").Value = Cuota(H.Range("C2").Value, H.Range("C4").Value, H.Range("C6").Value)
    H.Range("C8").NumberFormat = "$#,##0"
End Sub

' Escribe la tabla de amortización. mesAbono = 0 significa sin abono extra
Private Sub EscribirPlan(ByVal mesAbono As Long, ByVal abono As Double)
    Dim tasa As Double, saldo As Double, valorCuota As Double
    Dim interes As Double, capital As Double, pago As Double
    Dim mes As Long, plazo As Long, fila As Long

    tasa = H.Range("C4").Value
    plazo = H.Range("C6").Value
    saldo = H.Range("C2").Value
    valorCuota = Round(Cuota(saldo, tasa, plazo), 4)

    H.Range("C11:H130").ClearContents

    For mes = 1 To plazo
        fila = FILA_INICIO + mes - 1
        interes = saldo * tasa
        pago = valorCuota
        If mes = mesAbono Then pago = pago + abono
        ' Si el pago supera lo que se debe, solo se paga el saldo
        If pago > saldo + interes + 1 Then pago = saldo + interes
        capital = pago - interes

        H.Cells(fila, 3).Value = mes
        H.Cells(fila, 4).Value = saldo
        H.Cells(fila, 5).Value = pago
        H.Cells(fila, 6).Value = interes
        H.Cells(fila, 7).Value = capital
        saldo = saldo - capital
        If saldo < 1 Then saldo = 0
        H.Cells(fila, 8).Value = saldo

        If saldo = 0 Then Exit For
    Next mes

    H.Range("C11:C130").HorizontalAlignment = xlCenter
    H.Range("D11:H130").NumberFormat = "$ #,##0"
End Sub

Sub GenerarPlanPago()
    If Not DatosValidos() Then Exit Sub
    CalcularCuota
    EscribirPlan 0, 0
End Sub

Sub LimpiarSimulacion()
    H.Range("C2,C4,C6,C8").ClearContents
    H.Range("C11:H130").ClearContents
End Sub

Sub ResumenCredito()
    Dim valorCuota As Double, total As Double, monto As Double
    If Not DatosValidos() Then Exit Sub
    monto = H.Range("C2").Value
    valorCuota = Round(Cuota(monto, H.Range("C4").Value, H.Range("C6").Value), 4)
    total = valorCuota * H.Range("C6").Value
    MsgBox "Monto solicitado: " & Format(monto, "$ #,##0") & vbCrLf & _
           "Tasa mensual: " & Format(H.Range("C4").Value, "0.00%") & vbCrLf & _
           "Plazo: " & H.Range("C6").Value & " meses" & vbCrLf & _
           "Cuota mensual: " & Format(valorCuota, "$ #,##0") & vbCrLf & vbCrLf & _
           "Total a pagar: " & Format(total, "$ #,##0") & vbCrLf & _
           "Total de intereses: " & Format(total - monto, "$ #,##0"), _
           vbInformation, "Resumen del crédito (sin abonos)"
End Sub

Sub AbonoExtra()
    Dim mes As Variant, valor As Variant
    Dim plazo As Long, antes As Double, despues As Double, meses As Long

    If Not DatosValidos() Then Exit Sub
    plazo = H.Range("C6").Value

    mes = Application.InputBox("¿En qué cuota haces el abono? (1 a " & plazo & ")", "Abono extra", Type:=1)
    If VarType(mes) = vbBoolean Then Exit Sub
    valor = Application.InputBox("¿De cuánto es el abono a capital?", "Abono extra", Type:=1)
    If VarType(valor) = vbBoolean Then Exit Sub
    If mes < 1 Or mes > plazo Or mes <> Int(mes) Or valor <= 0 Then
        MsgBox "Revisa la cuota y el valor del abono.", vbExclamation
        Exit Sub
    End If

    CalcularCuota
    EscribirPlan 0, 0
    antes = Application.WorksheetFunction.Sum(H.Range("F11:F130"))
    EscribirPlan CLng(mes), CDbl(valor)
    despues = Application.WorksheetFunction.Sum(H.Range("F11:F130"))
    meses = Application.WorksheetFunction.Count(H.Range("C11:C130"))

    MsgBox "El crédito queda en " & meses & " cuotas." & vbCrLf & _
           "Ahorro en intereses: " & Format(antes - despues, "$ #,##0"), vbInformation, "Abono extra"
End Sub

Sub CompararPlazos()
    Dim otro As Variant, monto As Double, tasa As Double, plazo As Long
    Dim c1 As Double, c2 As Double

    If Not DatosValidos() Then Exit Sub
    monto = H.Range("C2").Value
    tasa = H.Range("C4").Value
    plazo = H.Range("C6").Value

    otro = Application.InputBox("¿Con qué plazo en meses quieres comparar?", "Comparar plazos", plazo * 2, Type:=1)
    If VarType(otro) = vbBoolean Then Exit Sub
    If otro < 1 Or otro <> Int(otro) Then
        MsgBox "Escribe un número entero de meses.", vbExclamation
        Exit Sub
    End If

    c1 = Cuota(monto, tasa, plazo)
    c2 = Cuota(monto, tasa, CLng(otro))
    MsgBox plazo & " meses: cuota " & Format(c1, "$ #,##0") & ", intereses " & Format(c1 * plazo - monto, "$ #,##0") & vbCrLf & _
           otro & " meses: cuota " & Format(c2, "$ #,##0") & ", intereses " & Format(c2 * otro - monto, "$ #,##0"), _
           vbInformation, "Comparar plazos"
End Sub

Sub ConvertirTasa()
    Dim anual As Variant, mensual As Double
    anual = Application.InputBox("Tasa efectiva anual en % (por ejemplo 14,9 o 14.9 según tu equipo)", "Convertir tasa", Type:=1)
    If VarType(anual) = vbBoolean Then Exit Sub
    If anual <= 0 Then Exit Sub

    mensual = (1 + anual / 100) ^ (1 / 12) - 1
    If MsgBox("Tasa mensual equivalente: " & Format(mensual, "0.0000%") & vbCrLf & vbCrLf & _
              "¿Usarla en la simulación?", vbYesNo + vbQuestion, "Convertir tasa") = vbYes Then
        H.Range("C4").Value = mensual
        H.Range("C4").NumberFormat = "0.00%"
        If DatosValidos() Then GenerarPlanPago
    End If
End Sub

Sub ExportarPDF()
    Dim archivo As Variant, ultima As Long, boton As Object
    ultima = H.Cells(131, 3).End(xlUp).Row
    If ultima < FILA_INICIO Then
        MsgBox "Primero genera el plan de pago.", vbExclamation
        Exit Sub
    End If
    archivo = Application.GetSaveAsFilename("Plan de pagos.pdf", "Archivos PDF (*.pdf), *.pdf")
    If VarType(archivo) = vbBoolean Then Exit Sub

    ' Todo el ancho en una sola hoja; si hay muchas cuotas, sigue hacia abajo
    With H.PageSetup
        .PrintArea = "$B$2:$H$" & ultima
        .PrintTitleRows = "$10:$10"
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
    End With

    ' Los botones no salen en el PDF
    On Error GoTo Restaurar
    For Each boton In H.Shapes
        boton.Visible = False
    Next boton
    H.ExportAsFixedFormat Type:=xlTypePDF, Filename:=archivo
    MsgBox "PDF guardado.", vbInformation

Restaurar:
    For Each boton In H.Shapes
        boton.Visible = True
    Next boton
    If Err.Number <> 0 Then MsgBox "No se pudo guardar el PDF: " & Err.Description, vbExclamation
End Sub
