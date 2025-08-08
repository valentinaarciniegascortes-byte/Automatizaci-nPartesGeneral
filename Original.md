Option Explicit

' Hacemos tblSrc global para poder usarlo dentro de GeneraParte
Dim tblSrc As ListObject

Sub GenerarYEnviarPartes()
    Dim wsPlan       As Worksheet
    Dim wsConf       As Worksheet
    Dim wsTpl        As Worksheet
    Dim dictClientes As Object
    Dim dictAggrServ As Object
    Dim dictAggrOps  As Object
    Dim dictAggrRows As Object
    Dim dictArchivos As Object
    Dim dictNombres  As Object
    Dim lastRow      As Long
    Dim i            As Long
    Dim ncli         As String
    Dim clienteNombre As String
    Dim rowTipo      As String
    Dim tipoDef      As String
    Dim email        As String
    Dim servicios    As String
    Dim operarios    As String
    Dim fechaParte   As String
    Dim numParte     As Long
    Dim arrOps       As Variant
    Dim idx          As Long
    Dim op           As Variant
    Dim maxOps       As Long
    Dim outPath      As String
    
    maxOps = 24
    
    ' --- Referencias a hojas y tabla origen ---
    Set wsPlan = ThisWorkbook.Worksheets("GENERAL_PARTES")
    Set tblSrc = wsPlan.ListObjects("Tabla1")    ' Tu tabla1 en GENERAL_PARTES
    Set wsConf = ThisWorkbook.Worksheets("CONFIG_CLIENTES")
    Set wsTpl = ThisWorkbook.Worksheets("PlantillaParte")
    
    fechaParte = Format(Date, "yyyy-mm-dd")
    
    ' --- Creación de diccionarios ---
    Set dictClientes = CreateObject("Scripting.Dictionary")
    Set dictAggrServ = CreateObject("Scripting.Dictionary")
    Set dictAggrOps = CreateObject("Scripting.Dictionary")
    Set dictAggrRows = CreateObject("Scripting.Dictionary")
    Set dictArchivos = CreateObject("Scripting.Dictionary")
    Set dictNombres = CreateObject("Scripting.Dictionary")
    
    ' 1) Cargo configuración de CONFIG_CLIENTES
    With wsConf
        For i = 2 To .Cells(.Rows.Count, "A").End(xlUp).Row
            ncli = CStr(.Cells(i, "A").Value)
            Dim cfgArr As Variant
            cfgArr = Array(.Cells(i, "B").Value, UCase(.Cells(i, "C").Value))
            If dictClientes.Exists(ncli) Then
                dictClientes(ncli) = cfgArr
            Else
                dictClientes.Add ncli, cfgArr
            End If
        Next i
    End With
    
    ' 2) Primera pasada: individuales vs. agrupados
    lastRow = wsPlan.Cells(wsPlan.Rows.Count, "A").End(xlUp).Row
    numParte = 1000
    
    For i = 2 To lastRow
        ' <-- Saltar ya enviados -->
        If UCase(Trim(wsPlan.Cells(i, "J").Value)) = "OK" Then GoTo Siguiente
        
        rowTipo = UCase(Trim(wsPlan.Cells(i, "A").Value))       ' TIPOPARTE
        ncli = CStr(wsPlan.Cells(i, "B").Value)                 ' NCLIENTE
        clienteNombre = wsPlan.Cells(i, "D").Value              ' CLIENTE
        
        If Not dictClientes.Exists(ncli) Then
            wsPlan.Cells(i, "J").Value = "NO_CFG"
            GoTo Siguiente
        End If
        
        If Not dictNombres.Exists(ncli) Then dictNombres.Add ncli, clienteNombre
        tipoDef = dictClientes(ncli)(1)
        email = dictClientes(ncli)(0)
        If rowTipo <> "A" And rowTipo <> "I" Then rowTipo = tipoDef
        
        servicios = wsPlan.Cells(i, "G").Value   ' SERVICIO
        operarios = wsPlan.Cells(i, "I").Value   ' Operarios
        arrOps = Split(operarios, ",")
        
        If rowTipo = "I" Then
            numParte = numParte + 1
            Call GeneraParte(wsTpl, clienteNombre, fechaParte, servicios, arrOps, _
                             numParte, maxOps, wsPlan, i, outPath)
            If Not dictArchivos.Exists(ncli) Then Set dictArchivos(ncli) = New Collection
            dictArchivos(ncli).Add outPath
        Else
            ' Acumular para agrupado
            If dictAggrServ.Exists(ncli) Then
                dictAggrServ(ncli) = dictAggrServ(ncli) & vbCrLf & servicios
            Else
                dictAggrServ.Add ncli, servicios
            End If
            
            If Not dictAggrOps.Exists(ncli) Then Set dictAggrOps(ncli) = CreateObject("Scripting.Dictionary")
            For Each op In arrOps
                dictAggrOps(ncli)(Trim(op)) = True
            Next op
            
            If Not dictAggrRows.Exists(ncli) Then Set dictAggrRows(ncli) = New Collection
            dictAggrRows(ncli).Add i
        End If
        
Siguiente:
    Next i
    
    ' 3) Generar/envío de partes agrupados
    Dim clienteAg As Variant
    For Each clienteAg In dictAggrServ.Keys
        numParte = numParte + 1
        servicios = dictAggrServ(clienteAg)
        
        Dim tempOps() As String
        Dim cnt As Long: cnt = 0
        ReDim tempOps(0 To dictAggrOps(clienteAg).Count - 1)
        For Each op In dictAggrOps(clienteAg).Keys
            tempOps(cnt) = op: cnt = cnt + 1
        Next op
        
        Call GeneraParte(wsTpl, dictNombres(clienteAg), fechaParte, servicios, _
                         tempOps, numParte, maxOps, wsPlan, dictAggrRows(clienteAg), outPath)
        If Not dictArchivos.Exists(clienteAg) Then Set dictArchivos(clienteAg) = New Collection
        dictArchivos(clienteAg).Add outPath
    Next
    
    ' 4) Enviar un solo mail por cliente
    For Each clienteAg In dictArchivos.Keys
        Call EnviarOutlookMultiple(dictClientes(clienteAg)(0), _
            "Partes de servicio - " & dictNombres(clienteAg) & " - " & fechaParte, _
            "Adjunto todos los partes generados para hoy.", _
            dictArchivos(clienteAg))
    Next
    
    MsgBox "Proceso completado.", vbInformation
End Sub


Private Sub GeneraParte( _
    ByVal wsTpl As Worksheet, _
    ByVal clienteNombre As String, _
    ByVal fechaP As String, _
    ByVal servicios As String, _
    ByVal arrOps As Variant, _
    ByVal numParte As Long, _
    ByVal maxOps As Long, _
    ByVal wsPlan As Worksheet, _
    ByVal filas As Variant, _
    ByVal outPath As String)

    Dim wbNew  As Workbook
    Dim wsNew  As Worksheet
    Dim idx    As Long
    Dim r      As Variant
    Dim rowIdx As Long
    Dim ncli   As String
    Dim tblRow As Range
    
    ' Copiar plantilla
    wsTpl.Copy
    Set wbNew = ActiveWorkbook
    Set wsNew = wbNew.Sheets(1)
    
    ' Rellenar marcadores
    RellenarMarcador wsNew, "<<Cliente>>", clienteNombre
    RellenarMarcador wsNew, "<<Fecha>>", fechaP
    RellenarMarcador wsNew, "<<NParte>>", CStr(numParte)
    RellenarMarcador wsNew, "<<Servicios>>", servicios
    
    For idx = LBound(arrOps) To UBound(arrOps)
        RellenarMarcador wsNew, "<<Operario" & (idx + 1) & ">>", Trim(arrOps(idx))
    Next idx
    For idx = UBound(arrOps) + 2 To maxOps
        RellenarMarcador wsNew, "<<Operario" & idx & ">>", ""
    Next idx
    
    ' Determinar fila en GENERAL_PARTES
    If TypeName(filas) = "Collection" Then
        rowIdx = filas(1)
    Else
        rowIdx = filas
    End If
    ncli = CStr(wsPlan.Cells(rowIdx, "B").Value)
    
    ' Exportar a PDF
    On Error Resume Next: MkDir ThisWorkbook.Path & "\Partes\": On Error GoTo 0
    outPath = ThisWorkbook.Path & "\Partes\" & ncli & "_" & numParte & ".pdf"
    wsNew.ExportAsFixedFormat Type:=xlTypePDF, Filename:=outPath, Quality:=xlQualityStandard
    
    ' Marcar en GENERAL_PARTES
    If TypeName(filas) = "Collection" Then
        For Each r In filas
            wsPlan.Cells(r, "H").Value = numParte   ' NPARTE
            wsPlan.Cells(r, "J").Value = "OK"        ' Check Enviado
            wsPlan.Rows(r).Interior.Color = RGB(198, 239, 206)
        Next r
    Else
        wsPlan.Cells(filas, "H").Value = numParte
        wsPlan.Cells(filas, "J").Value = "OK"
        wsPlan.Rows(filas).Interior.Color = RGB(198, 239, 206)
    End If
    
    ' Actualizar la tabla origen (Tabla1[NPARTE])
    Set tblRow = tblSrc.ListColumns("NCLIENTE").DataBodyRange.Find( _
                   What:=ncli, LookIn:=xlValues, LookAt:=xlWhole)
    If Not tblRow Is Nothing Then
        tblRow.Offset(0, tblSrc.ListColumns("NPARTE").Index _
                         - tblSrc.ListColumns("NCLIENTE").Index).Value = numParte
    End If
    
    wbNew.Close SaveChanges:=False
End Sub


Private Sub RellenarMarcador(ByVal ws As Worksheet, ByVal marcador As String, ByVal valor As String)
    Dim c As Range
    For Each c In ws.UsedRange
        If InStr(c.Value, marcador) > 0 Then
            c.Value = Replace(c.Value, marcador, valor)
        End If
    Next c
End Sub


Private Sub EnviarOutlookMultiple(destino As String, asunto As String, cuerpo As String, archivos As Collection)
    Dim olApp  As Object
    Dim olMail As Object
    Dim f      As Variant
    Set olApp = GetObject(Class:="Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    Set olMail = olApp.CreateItem(0)
    With olMail
        .To = destino
        .Subject = asunto
        .Body = cuerpo
        For Each f In archivos
            If Dir(f) <> "" Then .Attachments.Add f
        Next f
        .Send
    End With
End Sub



