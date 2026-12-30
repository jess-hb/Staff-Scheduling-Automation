Attribute VB_Name = "StaffScheduling"
Option Explicit

'=== HORARIOS STAFF SCHEDULE ===
'1) Ejecuta CrearPlantilla UNA sola vez.
'2) Cada semana: llena Config y ejecuta GenerarHorario.
'3) Para pasar a la semana siguiente ejecuta SiguienteSemana.

Private Const FILA1 As Long = 2      'primera fila de datos en Personal
Private Sch(1 To 60, 0 To 6) As String
Private Acum(1 To 60) As Long        'dias en DISH de semanas anteriores

'---------------- PLANTILLA ----------------
Public Sub CrearPlantilla()
    Dim p As Worksheet, c As Worksheet, h As Worksheet, r As Long, nom As Variant
        For Each nom In Array("Personal", "Config", "Historial")
        If Existe(CStr(nom)) Then
            MsgBox "Ya existe una hoja llamada " & nom & ". Usa un libro nuevo o cambiale el nombre."
            Exit Sub
        End If
    Next
    Set p = NuevaHoja("Personal")
    p.Range("A1:L1").Value = Array("Nombre", "Puesto", "Seccion", "Lun", "Mar", "Mie", "Jue", "Vie", "Sab", "Dom", "TurnoBase", "DishDomingo")
    r = FILA1
    'Rotativos: turno de la semana de referencia (5-ene) y si hicieron DISH el domingo 11-ene
    For Each nom In Array("Staff 01,AM,NO", "Staff 02,AM,SI", "Staff 03,AM,NO", "Staff 04,AM,NO", "Staff 05,AM,SI", "Staff 06,AM,NO", _
                          "Staff 07,PM,NO", "Staff 08,PM,SI", "Staff 09,PM,NO", "Staff 10,PM,NO", "Staff 11,PM,SI", "Staff 12,PM,NO")
        p.Cells(r, 1).Value = Split(nom, ",")(0)
        p.Cells(r, 2).Value = "Support/Dishroom"
        p.Cells(r, 3).Value = "ROTATIVO"
        p.Cells(r, 11).Value = Split(nom, ",")(1)
        p.Cells(r, 12).Value = Split(nom, ",")(2)
        r = r + 1
    Next
    'Fijos: nombre, puesto, seccion, dia de descanso (0=Lun ... 6=Dom, -1=ninguno)
    For Each nom In Array("Staff 13,Food Service Director,CULINARY,0", "Staff 14,KM/Head Chef,CULINARY,1", "Staff 15,AM Chef,CULINARY,2", _
        "Staff 16,PM Chef,CULINARY,3", "Staff 17,Special Diets Chef,CULINARY,4", "Staff 18,Baker,CULINARY,5", "Staff 19,Service Manager,CULINARY,6", "Staff 20,Noar Cook,CULINARY,0", _
        "Staff 21,AM Chef Assistant,AM,1", "Staff 22,AM Cold Bar,AM,2", "Staff 23,Baker Assistant,AM,3", "Staff 24,FOH Assistant,AM,4", _
        "Staff 25,Special Diets Assistant,AM,5", "Staff 26,Stewart,AM,6", "Staff 27,Stewart,AM,0", _
        "Staff 28,PM Chef Assistant,PM,1", "Staff 29,PM Chef Assistant,PM,2", "Staff 30,Baker Assistant,PM,3", "Staff 31,PM Salad Bar,PM,4", "Staff 32,FOH PM Assistant,PM,5", _
        "Staff 33,NOAR,NOAR,6", "Staff 34,NOAR,NOAR,0")
        Dim q As Variant, d As Long
        q = Split(nom, ",")
        p.Cells(r, 1).Value = q(0): p.Cells(r, 2).Value = q(1): p.Cells(r, 3).Value = q(2)
        For d = 0 To 6
            If d = CLng(q(3)) Then
                p.Cells(r, 4 + d).Value = "OFF"
            ElseIf q(1) = "Stewart" Then
                p.Cells(r, 4 + d).Value = IIf(d Mod 2 = 0, "6:00 AM", "10:00 AM")
            Else
                p.Cells(r, 4 + d).Value = "On"
            End If
            If q(1) = "Stewart" Then p.Cells(r, 4 + d).NumberFormat = "h:mm AM/PM"
        Next d
        r = r + 1
    Next
    p.Rows(1).Font.Bold = True
    p.Columns("A:L").AutoFit

    Set c = NuevaHoja("Config")
    c.Range("A1").Value = "CONFIGURACION SEMANAL"
    c.Range("A2").Value = "Lunes a generar": c.Range("B2").Value = DateSerial(2026, 1, 12)
    c.Range("A3").Value = "Lunes de referencia": c.Range("B3").Value = DateSerial(2026, 1, 5)
    c.Range("B2:B3").NumberFormat = "dd/mm/yyyy"
    c.Range("B2").Interior.Color = vbYellow
    c.Range("A5").Value = "Descansos solicitados (solo equipo rotativo)"
    c.Range("A6:B6").Value = Array("Nombre", "Dia")
    c.Range("A7:B18").Interior.Color = vbYellow
    c.Range("D6:E6").Value = Array("Lista nombres", "Lista dias")
    c.Range("D7:D18").Value = p.Range("A2:A13").Value
    c.Range("E7:E12").Value = Application.Transpose(Array("Lunes", "Martes", "Miercoles", "Jueves", "Sabado", "Domingo"))
    c.Columns("D:E").ColumnWidth = 16
    On Error Resume Next   'si la lista falla, se puede escribir el nombre a mano
    c.Range("A7:A18").Validation.Delete
    c.Range("A7:A18").Validation.Add Type:=xlValidateList, Formula1:="=$D$7:$D$18"
    c.Range("B7:B18").Validation.Delete
    c.Range("B7:B18").Validation.Add Type:=xlValidateList, Formula1:="=$E$7:$E$12"
    On Error GoTo 0
    c.Range("A1,A5,A6:B6").Font.Bold = True
    c.Columns("A").ColumnWidth = 24: c.Columns("B").ColumnWidth = 14

    Set h = NuevaHoja("Historico")
    h.Range("A1:C1").Value = Array("Lunes", "Nombre", "DishDomingo")
    For r = FILA1 To FILA1 + 11
        h.Cells(r, 1).Value = DateSerial(2026, 1, 5)
        h.Cells(r, 2).Value = p.Cells(r, 1).Value
        h.Cells(r, 3).Value = p.Cells(r, 12).Value
    Next r
    h.Columns(1).NumberFormat = "dd/mm/yyyy"
    h.Columns("A:C").ColumnWidth = 14
    c.Activate
    MsgBox "Plantilla lista. Llena Config y ejecuta GenerarHorario."
End Sub


'---------------- GENERAR ----------------
Public Sub GenerarHorario()
    Dim p As Worksheet, c As Worksheet, lunes As Date, ref As Date
    Dim n As Long, i As Long, f As Long, d As Long, semanas As Long
    Dim turno(1 To 60) As String, pedido(1 To 60) As Long, prevDom(1 To 60) As Boolean
    Dim hayHist As Boolean, nombre As String, dia As Long, t As Variant

    If Not Existe("Personal") Then MsgBox "Primero ejecuta CrearPlantilla.": Exit Sub
    Set p = ThisWorkbook.Worksheets("Personal")
    Set c = ThisWorkbook.Worksheets("Config")
    If Not IsDate(c.Range("B2").Value) Then MsgBox "Escribe una fecha valida en B2.": Exit Sub
    lunes = c.Range("B2").Value: ref = c.Range("B3").Value
    If Weekday(lunes, vbMonday) <> 1 Then MsgBox "B2 debe ser un LUNES.": Exit Sub

    n = p.Cells(p.Rows.Count, 1).End(xlUp).Row
    semanas = CLng(lunes - ref) \ 7
    Erase Sch

    For i = FILA1 To n
        pedido(i) = -1
        If p.Cells(i, 3).Value = "ROTATIVO" Then
            turno(i) = p.Cells(i, 11).Value
            If Abs(semanas) Mod 2 = 1 Then turno(i) = IIf(turno(i) = "AM", "PM", "AM")
        End If
    Next i

    'Solicitudes de descanso
    For f = 7 To 18
        nombre = Trim(c.Cells(f, 1).Value)
        If nombre <> "" Then
            dia = NumDia(c.Cells(f, 2).Value)
            If dia = 4 Then MsgBox "El viernes nadie descansa (" & nombre & ").": Exit Sub
            If dia < 0 Then MsgBox "Falta un dia valido para " & nombre & ".": Exit Sub
            For i = FILA1 To n
                If p.Cells(i, 1).Value = nombre And p.Cells(i, 3).Value = "ROTATIVO" Then Exit For
            Next i
            If i > n Then MsgBox nombre & " no es del equipo rotativo.": Exit Sub
            If pedido(i) >= 0 Then MsgBox nombre & " aparece dos veces.": Exit Sub
            pedido(i) = dia
        End If
    Next f

        'Historial: DISH acumulado y DISH del domingo anterior
    Erase Acum
    With ThisWorkbook.Worksheets("Historico")
        For f = 2 To .Cells(.Rows.Count, 1).End(xlUp).Row
            If CDate(.Cells(f, 1).Value) = lunes - 7 Then hayHist = True
            For i = FILA1 To n
                If p.Cells(i, 1).Value = .Cells(f, 2).Value Then
                    If CDate(.Cells(f, 1).Value) < lunes Then Acum(i) = Acum(i) + Val(.Cells(f, 4).Value)
                    If CDate(.Cells(f, 1).Value) = lunes - 7 Then prevDom(i) = (.Cells(f, 3).Value = "SI")
                End If
            Next i
        Next f
    End With

    Randomize
    For Each t In Array("AM", "PM")
        If Not ArmarTurno(p, n, CStr(t), turno, pedido, prevDom) Then
            MsgBox "No es posible cumplir las reglas en el turno " & t & "." & vbCrLf & _
                   "Revisa cuantas personas pidieron el mismo dia.", vbExclamation
            Exit Sub
        End If
    Next

    Escribir p, n, lunes, turno
    GuardarHistorial p, n, lunes
    If Not hayHist Then MsgBox "Aviso: no hay historial de la semana anterior; revisa que nadie repita DISH domingo-lunes."
End Sub

Private Function ArmarTurno(p As Worksheet, n As Long, t As String, turno() As String, _
                            pedido() As Long, prevDom() As Boolean) As Boolean
    Dim idx(1 To 60) As Long, m As Long, i As Long, k As Long, d As Long, intento As Long
    Dim libre(1 To 60) As Long, ayer(1 To 60) As Boolean, hoy(1 To 60) As Boolean
    Dim veces(1 To 60) As Long, cuenta(0 To 6) As Long
    Dim presentes As Long, minFOH As Long, meta As Long, elegibles As Long
    Dim mejor As Long, puntaje As Double, menor As Double, ok As Boolean

    For i = FILA1 To n
        If turno(i) = t Then m = m + 1: idx(m) = i
    Next i

    For intento = 1 To 3000
        For d = 0 To 6: cuenta(d) = 0: Next d
        For k = 1 To m
            i = idx(k)
            libre(i) = pedido(i): ayer(i) = prevDom(i): veces(i) = 0
            If libre(i) >= 0 Then cuenta(libre(i)) = cuenta(libre(i)) + 1
        Next k
        'Descansos libres: se reparten en los dias con menos descansos
        For k = 1 To m
            i = idx(k)
            If pedido(i) < 0 Then
                menor = 1000
                For d = 0 To 6
                    If d <> 4 Then
                        puntaje = cuenta(d) + Rnd() * 0.9
                        If puntaje < menor Then menor = puntaje: mejor = d
                    End If
                Next d
                libre(i) = mejor: cuenta(mejor) = cuenta(mejor) + 1
            End If
        Next k

        ok = True
        For d = 0 To 6
            minFOH = IIf(AsistenteFOHLibre(p, n, t, d), 2, 1)
            presentes = 0: elegibles = 0
            For k = 1 To m
                i = idx(k): hoy(i) = False
                If libre(i) = d Then
                    Sch(i, d) = "OFF"
                Else
                    Sch(i, d) = "FOH"
                    presentes = presentes + 1
                    If Not ayer(i) Then elegibles = elegibles + 1
                End If
            Next k
            meta = presentes \ 2
            If meta > presentes - minFOH Then meta = presentes - minFOH
            If intento > 300 And meta > 2 Then meta = 2
            If meta > elegibles Then meta = elegibles
            If meta < 2 Then ok = False: Exit For

            Do While meta > 0
                menor = 1000
                For k = 1 To m
                    i = idx(k)
                    If Sch(i, d) = "FOH" And Not ayer(i) Then
                        puntaje = Acum(i) + veces(i) + Rnd() * 1.5
                        If puntaje < menor Then menor = puntaje: mejor = i
                    End If
                Next k
                Sch(mejor, d) = "DISH": hoy(mejor) = True: veces(mejor) = veces(mejor) + 1
                meta = meta - 1
            Loop
            For k = 1 To m
                ayer(idx(k)) = hoy(idx(k))
            Next k
        Next d
        If ok Then ArmarTurno = True: Exit Function
    Next intento
End Function

Private Function AsistenteFOHLibre(p As Worksheet, n As Long, t As String, d As Long) As Boolean
    Dim i As Long
    For i = FILA1 To n
        If p.Cells(i, 3).Value = t And InStr(1, p.Cells(i, 2).Value, "FOH", vbTextCompare) > 0 Then
            If UCase(p.Cells(i, 4 + d).Value) = "OFF" Then AsistenteFOHLibre = True
        End If
    Next i
End Function

'---------------- SALIDA ----------------
Private Sub Escribir(p As Worksheet, n As Long, lunes As Date, turno() As String)
    Dim s As Worksheet, nombreHoja As String, r As Long, d As Long
    nombreHoja = "Sem " & Format(lunes, "dd-mm-yy")
    If Existe(nombreHoja) Then
        Application.DisplayAlerts = False
        ThisWorkbook.Worksheets(nombreHoja).Delete
        Application.DisplayAlerts = True
    End If
    Set s = NuevaHoja(nombreHoja)
    s.Range("A1").Value = "STAFF SCHEDULE " & Year(lunes)
    s.Range("A1:B2").Merge
    s.Range("A1").Font.Size = 18: s.Range("A1").Font.Bold = True
    For d = 0 To 6
        s.Cells(1, 3 + d).Value = Array("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")(d)
        s.Cells(2, 3 + d).Value = lunes + d
    Next d
    s.Range("C2:I2").NumberFormat = "m.d.yy"
    s.Range("A1:I2").Font.Bold = True

    r = 3
    Titulo s, r, "CULINARY PROFESSIONALS"
    Bloque p, s, n, r, "CULINARY", turno
    Titulo s, r, "KITCHEN STAFF (6 AM - 5 PM) (Meal Breaks 7:15-7:45 AM & 11:20-11:50 AM)"
    Bloque p, s, n, r, "AM", turno
    Bloque p, s, n, r, "R-AM", turno
    Totales s, r, "AM", n, turno
    Titulo s, r, "KITCHEN STAFF (10 AM - 9 PM) (Meal Breaks 11:20-11:50 AM & 4:45-5:15 PM)"
    Bloque p, s, n, r, "R-PM", turno
    Bloque p, s, n, r, "PM", turno
    Totales s, r, "PM", n, turno
    Titulo s, r, "NOAR STAFF (6 AM - 5 PM) (Meal Breaks 7:15-7:45 AM & 12:00-12:30 PM)"
    Bloque p, s, n, r, "NOAR", turno

    s.Range(s.Cells(1, 1), s.Cells(r - 1, 9)).Borders.LineStyle = xlContinuous
    s.Range(s.Cells(1, 1), s.Cells(r - 1, 9)).HorizontalAlignment = xlCenter
    s.Cells(r, 1).Value = "Starting times are not negotiable. Schedule subject to change at manager discretion."
    s.Cells(r + 1, 1).Value = "No shifts are complete until you have been checked out by a chef or manager."
    s.Columns("A").ColumnWidth = 14: s.Columns("B").ColumnWidth = 24: s.Columns("C:I").ColumnWidth = 12
    With s.PageSetup
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
    End With
    s.Activate
End Sub

Private Sub Titulo(s As Worksheet, r As Long, texto As String)
    With s.Range(s.Cells(r, 1), s.Cells(r, 9))
        .Merge
        .Font.Bold = True
        .Interior.Color = RGB(189, 215, 238)
    End With
    s.Cells(r, 1).Value = texto
    r = r + 1
End Sub

Private Sub Bloque(p As Worksheet, s As Worksheet, n As Long, r As Long, sec As String, turno() As String)
    Dim i As Long, d As Long, va As Boolean
    For i = FILA1 To n
        If Left(sec, 2) = "R-" Then
            va = (turno(i) = Mid(sec, 3))
        Else
            va = (p.Cells(i, 3).Value = sec)
        End If
        If va Then
            s.Cells(r, 1).Value = p.Cells(i, 1).Value
            s.Cells(r, 2).Value = p.Cells(i, 2).Value
            For d = 0 To 6
                If turno(i) <> "" Then
                    s.Cells(r, 3 + d).Value = Sch(i, d)
                Else
                    s.Cells(r, 3 + d).NumberFormat = p.Cells(i, 4 + d).NumberFormat
                    s.Cells(r, 3 + d).Value = p.Cells(i, 4 + d).Value
                End If
                If UCase(s.Cells(r, 3 + d).Text) = "OFF" Then
                    s.Cells(r, 3 + d).Interior.Color = vbBlack
                    s.Cells(r, 3 + d).Font.Color = vbWhite
                End If
            Next d
            r = r + 1
        End If
    Next i
End Sub

Private Sub Totales(s As Worksheet, r As Long, t As String, n As Long, turno() As String)
    Dim d As Long, i As Long, nd As Long, nf As Long
    s.Cells(r, 1).Value = "Control " & t
    s.Cells(r, 2).Value = "DISH / FOH (rotativos)"
    For d = 0 To 6
        nd = 0: nf = 0
        For i = FILA1 To n
            If turno(i) = t Then
                If Sch(i, d) = "DISH" Then nd = nd + 1
                If Sch(i, d) = "FOH" Then nf = nf + 1
            End If
        Next i
        s.Cells(r, 3 + d).NumberFormat = "@"
        s.Cells(r, 3 + d).Value = nd & " / " & nf
    Next d
    s.Range(s.Cells(r, 1), s.Cells(r, 9)).Font.Italic = True
    r = r + 1
End Sub

Private Sub GuardarHistorial(p As Worksheet, n As Long, lunes As Date)
    Dim h As Worksheet, f As Long, i As Long, d As Long, dias As Long
    Set h = ThisWorkbook.Worksheets("Historico")
    h.Range("D1").Value = "DiasDish"
    For f = h.Cells(h.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        If CDate(h.Cells(f, 1).Value) = lunes Then h.Rows(f).Delete
    Next f
    f = h.Cells(h.Rows.Count, 1).End(xlUp).Row + 1
    For i = FILA1 To n
        If p.Cells(i, 3).Value = "ROTATIVO" Then
            dias = 0
            For d = 0 To 6
                If Sch(i, d) = "DISH" Then dias = dias + 1
            Next d
            h.Cells(f, 1).Value = lunes
            h.Cells(f, 2).Value = p.Cells(i, 1).Value
            h.Cells(f, 3).Value = IIf(Sch(i, 6) = "DISH", "SI", "NO")
            h.Cells(f, 4).Value = dias
            f = f + 1
        End If
    Next i
    ActualizarContador p, n
End Sub

Private Sub ActualizarContador(p As Worksheet, n As Long)
    Dim s As Worksheet, actual As Object, i As Long, r As Long
    Set actual = ActiveSheet
    If Existe("Contador") Then
        Set s = ThisWorkbook.Worksheets("Contador")
    Else
        Set s = NuevaHoja("Contador")
    End If
    s.Cells.Clear
    s.Range("A1:B1").Value = Array("Nombre", "Dias en DISH")
    s.Range("A1:B1").Font.Bold = True
    r = 2
    For i = FILA1 To n
        If p.Cells(i, 3).Value = "ROTATIVO" Then
            s.Cells(r, 1).Value = p.Cells(i, 1).Value
            s.Cells(r, 2).Formula = "=SUMIF(Historico!B:B,A" & r & ",Historico!D:D)"
            r = r + 1
        End If
    Next i
    s.Columns("A:B").ColumnWidth = 16
    actual.Activate
End Sub

'---------------- UTILIDADES ----------------
Public Sub SiguienteSemana()
    With ThisWorkbook.Worksheets("Config")
        .Range("B2").Value = .Range("B2").Value + 7
        .Range("A7:B18").ClearContents
        .Activate
    End With
End Sub

Private Function NumDia(ByVal texto As String) As Long
    Dim dias As Variant, i As Long
    dias = Array("lunes", "martes", "miercoles", "jueves", "viernes", "sabado", "domingo")
    NumDia = -1
    For i = 0 To 6
        If LCase(Trim(texto)) = dias(i) Then NumDia = i
    Next i
End Function

Private Function Existe(nombre As String) As Boolean
    Dim w As Object
    For Each w In ThisWorkbook.Sheets
        If StrComp(w.Name, nombre, vbTextCompare) = 0 Then Existe = True
    Next
End Function

Private Function NuevaHoja(nombre As String) As Worksheet
    Set NuevaHoja = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    NuevaHoja.Name = nombre
End Function
