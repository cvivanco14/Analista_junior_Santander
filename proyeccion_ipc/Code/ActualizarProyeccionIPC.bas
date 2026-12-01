Attribute VB_Name = "ActualizarProyeccionIPC"
Option Explicit

' =====================================================================================================
' Actualizar Proyección IPC desde Excel (cuando el cortafuego no deja que Python descargue datos)
'
' Qué hace ActualizarProyeccionIPC:
'   1. Descarga con Excel (MSXML2.XMLHTTP, igual que DescargarIPC_INE) todo lo que lista
'      Inputs\descargas_macro.csv: cuadros del IPC del INE, series de la BDE del BCCh y las páginas de
'      búsqueda de los supermercados (nowcast de alimentos).
'   2. Corre Code\proyeccion_ipc.py --desde-macro (sin red): procesa lo descargado, reestima los modelos y
'      deja los resultados en Outputs\temporal\IPC_Chile_Proyecciones_nuevo.xlsx.
'   3. Abre Outputs\IPC_Chile_Proyecciones.xlsx (tu libro, que sigue siendo .xlsx), deja un respaldo en
'      Outputs\respaldo\ y pega esos resultados hoja por hoja (fórmulas, valores y formatos desde A1). Las
'      hojas que no genera el script, y las columnas a la derecha de lo que escribe, no se tocan.
'   4. Guarda el libro (no lo reemplaza por uno nuevo) y lo deja abierto.
'
' Instalación (una vez), en un libro lanzador aparte:
'   - Libro en blanco > Alt+F11 > Archivo > Importar archivo... > Code\ActualizarProyeccionIPC.bas.
'   - Guardarlo como "Libro de Excel habilitado para macros" en la carpeta proyeccion_ipc (p. ej.
'     Actualizar_Proyeccion_IPC.xlsm), junto a Code, Inputs y Outputs.
'   - Opcional: un botón (Insertar > Formas, clic derecho > Asignar macro) con ActualizarProyeccionIPC.
'
' Variables de entorno (opcionales):
'   BCCH_USER / BCCH_PASS   usuario y clave de la API de la BDE. Sin ellas no se actualizan las series
'                           macro y de expectativas (se usan las anteriores); el IPC del INE sí se actualiza.
'   PYTHON_IPC              ruta de python.exe si no está en las ubicaciones habituales de Anaconda.
'   PROYECCION_IPC_DIR      carpeta del proyecto (la que tiene Code, Inputs y Outputs) si el libro está en
'                           otro lugar o en una ruta de OneDrive que Excel muestra como https://...
' =====================================================================================================

Private Const ARCHIVO_SCRIPT As String = "Code\proyeccion_ipc.py"
Private Const LIBRO_NUEVO As String = "Outputs\temporal\IPC_Chile_Proyecciones_nuevo.xlsx"
Private Const MANIFIESTO As String = "Inputs\descargas_macro.csv"
Private Const LOG_PYTHON As String = "Outputs\temporal\log_macro.txt"
Private Const LIBRO_DESTINO As String = "Outputs\IPC_Chile_Proyecciones.xlsx"

' Modo silencioso: cuando la macro la corre Python (proyeccion_ipc.py --via-excel), sin ventanas ni preguntas
Private mSilencioso As Boolean, mMensajes As String, mCarpeta As String, mPython As String

Public Function EjecutarDesdePython(ByVal carpeta As String, ByVal python As String) As String
    mSilencioso = True
    mMensajes = ""
    mCarpeta = carpeta
    mPython = python
    On Error GoTo Fallo
    ActualizarProyeccionIPC
    EjecutarDesdePython = mMensajes
    GoTo Fin
Fallo:
    EjecutarDesdePython = mMensajes & "ERROR en la macro: " & Err.Description
Fin:
    mSilencioso = False
    mCarpeta = ""
    mPython = ""
End Function

Private Function Aviso(ByVal texto As String, Optional ByVal estilo As Long = 0, _
                       Optional ByVal titulo As String = "") As Long
    If mSilencioso Then
        mMensajes = mMensajes & texto & vbCrLf
        Aviso = vbOK
    Else
        Aviso = MsgBox(texto, estilo, "Actualizar Proyección IPC")
    End If
End Function

Public Sub ActualizarProyeccionIPC()
    Dim carpeta As String, resumen As String, codigo As Long

    carpeta = CarpetaProyecto()
    If carpeta = "" Then Exit Sub

    If Not mSilencioso Then If Aviso("Se descargarán los datos del INE, la BDE y los supermercados, se correrá el modelo y se " & _
              "actualizará " & LIBRO_DESTINO & " (con respaldo previo)." & vbCrLf & vbCrLf & "Carpeta del proyecto:" & _
              vbCrLf & carpeta & vbCrLf & vbCrLf & "¿Continuar?", vbQuestion + vbOKCancel, _
              "Actualizar Proyección IPC") <> vbOK Then Exit Sub

    ' 1. Descargas
    resumen = DescargarTodo(carpeta)
    If Left(resumen, 6) = "ERROR:" Then
        Aviso Mid(resumen, 7), vbCritical, "Actualizar Proyección IPC"
        Exit Sub
    End If

    ' 2. Modelo (Python, sin red)
    Application.StatusBar = "Corriendo el modelo en Python (1-2 minutos)..."
    codigo = CorrerPython(carpeta)
    Application.StatusBar = False
    If codigo <> 0 Then
        Aviso "Python terminó con error (código " & codigo & ")." & vbCrLf & vbCrLf & _
               UltimasLineas(carpeta & "\" & LOG_PYTHON, 15) & vbCrLf & vbCrLf & _
               "Log completo: " & carpeta & "\" & LOG_PYTHON & vbCrLf & vbCrLf & resumen, _
               vbCritical, "Actualizar Proyección IPC"
        Exit Sub
    End If

    ' 3. Abrir el libro de trabajo, respaldo, pegar resultados y guardar
    Dim destino As Workbook
    Set destino = AbrirDestino(carpeta)
    If destino Is Nothing Then Exit Sub
    RespaldarLibro carpeta, destino
    PegarResultados carpeta & "\" & LIBRO_NUEVO, destino
    destino.Save
    If mSilencioso And Not destino Is ThisWorkbook Then
        destino.Close SaveChanges:=False                  ' ya se guardó; Excel corre oculto
    Else
        destino.Activate
    End If

    Aviso "Proyección IPC actualizada." & vbCrLf & vbCrLf & resumen & vbCrLf & vbCrLf & _
           UltimasLineas(carpeta & "\" & LOG_PYTHON, 6), vbInformation, "Actualizar Proyección IPC"
End Sub

' ------------------------------------------------------------------------------------------------------
' Descargas
' ------------------------------------------------------------------------------------------------------
Private Function DescargarTodo(ByVal carpeta As String) As String
    Dim texto As String, lineas() As String, campos() As String
    Dim i As Long, total As Long, ok As Long
    Dim url As String, destino As String, tipo As String, fecha As String
    Dim usuario As String, clave As String
    Dim nIne As Long, okIne As Long, nBde As Long, okBde As Long, nSup As Long, okSup As Long
    Dim tiendaCaida As String, tienda As String

    If Dir(carpeta & "\" & MANIFIESTO) = "" Then
        DescargarTodo = "ERROR:No encuentro " & carpeta & "\" & MANIFIESTO & "." & vbCrLf & _
                        "Viene en el repositorio; si falta, corre una vez proyeccion_ipc.py para generarlo."
        Exit Function
    End If
    texto = LeerUTF8(carpeta & "\" & MANIFIESTO)
    lineas = Split(Replace(texto, vbCr, ""), vbLf)
    fecha = Format(Date, "yyyy-mm-dd")
    usuario = Environ("BCCH_USER")
    clave = Environ("BCCH_PASS")

    For i = 1 To UBound(lineas)                     ' la línea 0 es el encabezado
        If Trim(lineas(i)) <> "" Then total = total + 1
    Next i

    For i = 1 To UBound(lineas)
        If Trim(lineas(i)) = "" Then GoTo Siguiente
        campos = Split(lineas(i), ";")
        If UBound(campos) < 2 Then GoTo Siguiente
        tipo = campos(0)
        url = campos(1)
        destino = carpeta & "\" & Replace(campos(2), "{FECHA}", fecha)
        ok = ok + 1
        Application.StatusBar = "Descargando " & ok & " de " & total & " (" & tipo & ")..."
        DoEvents

        Select Case tipo
            Case "INE"
                nIne = nIne + 1
                If Descargar(url, destino, True) Then okIne = okIne + 1
            Case "BDE"
                nBde = nBde + 1
                If usuario <> "" And clave <> "" Then
                    url = Replace(Replace(url, "{USER}", CodificarURL(usuario)), "{PASS}", CodificarURL(clave))
                    If Descargar(url, destino, False) Then okBde = okBde + 1
                End If
            Case "SUPER"
                nSup = nSup + 1
                tienda = Split(Mid(destino, InStrRev(destino, "\") + 1), "_")(0)
                If InStr(tiendaCaida, "|" & tienda & "|") = 0 Then
                    If Descargar(url, destino, False) Then
                        okSup = okSup + 1
                    ElseIf Mid(destino, InStrRev(destino, "\") + 1) = tienda & "_" & PrimerCodigo(lineas, tienda) Then
                        tiendaCaida = tiendaCaida & "|" & tienda & "|"   ' si la primera búsqueda falla, se salta la tienda
                    End If
                End If
        End Select
Siguiente:
    Next i
    Application.StatusBar = False

    If okIne = 0 Then
        DescargarTodo = "ERROR:No pude descargar ningún archivo del INE (" & nIne & " intentos)." & vbCrLf & _
                        "Revisa la conexión o abre en el navegador:" & vbCrLf & UrlDeTipo(lineas, "INE")
        Exit Function
    End If
    DescargarTodo = "INE: " & okIne & " de " & nIne & " archivos." & vbCrLf & _
                    IIf(usuario = "" Or clave = "", "BDE: sin BCCH_USER / BCCH_PASS, se usan las series anteriores.", _
                        "BDE: " & okBde & " de " & nBde & " series.") & vbCrLf & _
                    "Supermercados: " & okSup & " de " & nSup & " páginas."
End Function

Private Function Descargar(ByVal url As String, ByVal destino As String, ByVal esExcel As Boolean) As Boolean
    Dim http As Object, stream As Object, cuerpo() As Byte
    On Error GoTo Fallo
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    ' parámetro aleatorio para no recibir una copia vieja desde la caché de Windows
    http.Open "GET", url & IIf(InStr(url, "?") > 0, "&", "?") & "nocache=" & Format(Now, "yyyymmddhhnnss"), False
    http.setRequestHeader "Cache-Control", "no-cache"
    http.setRequestHeader "Pragma", "no-cache"
    http.Send
    If http.Status <> 200 Then GoTo Fallo
    cuerpo = http.responseBody
    If esExcel Then                               ' un .xlsx es un zip: empieza con "PK"
        If UBound(cuerpo) < 2 Then GoTo Fallo
        If cuerpo(0) <> 80 Or cuerpo(1) <> 75 Then GoTo Fallo
    End If
    CrearCarpeta Left(destino, InStrRev(destino, "\") - 1)
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.Write cuerpo
    stream.SaveToFile destino, 2
    stream.Close
    Descargar = True
    Exit Function
Fallo:
    Descargar = False
End Function

' ------------------------------------------------------------------------------------------------------
' Python
' ------------------------------------------------------------------------------------------------------
Private Function CorrerPython(ByVal carpeta As String) As Long
    Dim exe As String, cmd As String, logf As String
    exe = IIf(mPython <> "", mPython, BuscarPython())
    logf = carpeta & "\" & LOG_PYTHON
    CrearCarpeta Left(logf, InStrRev(logf, "\") - 1)
    ' -X utf8: la consola de Windows no tiene los caracteres de los mensajes del script
    cmd = "cmd /c """ & IIf(InStr(exe, "\") > 0, """" & exe & """", exe) & " -X utf8 """ & _
          carpeta & "\" & ARCHIVO_SCRIPT & """ --desde-macro > """ & logf & """ 2>&1"""
    CorrerPython = CreateObject("WScript.Shell").Run(cmd, 0, True)
End Function

Private Function BuscarPython() As String
    Dim candidatos As Variant, c As Variant, perfil As String, local_ As String
    If Environ("PYTHON_IPC") <> "" Then
        BuscarPython = Environ("PYTHON_IPC")
        Exit Function
    End If
    perfil = Environ("USERPROFILE")
    local_ = Environ("LOCALAPPDATA")
    candidatos = Array(perfil & "\anaconda3\python.exe", perfil & "\Anaconda3\python.exe", _
                       local_ & "\anaconda3\python.exe", local_ & "\Anaconda3\python.exe", _
                       perfil & "\miniconda3\python.exe", "C:\ProgramData\anaconda3\python.exe", _
                       "C:\ProgramData\Anaconda3\python.exe", "C:\Anaconda3\python.exe")
    For Each c In candidatos
        If Len(Dir(c)) > 0 Then
            BuscarPython = c
            Exit Function
        End If
    Next c
    BuscarPython = "python"
End Function

' ------------------------------------------------------------------------------------------------------
' Pegar resultados en este libro
' ------------------------------------------------------------------------------------------------------
Private Function AbrirDestino(ByVal carpeta As String) As Workbook
    ' Libro de trabajo: este mismo si la macro está dentro de él; si no, Outputs\IPC_Chile_Proyecciones.xlsx
    ' (se usa si ya está abierto; si no existe, se crea copiando el de la corrida).
    Dim ruta As String, wb As Workbook, nombre As String
    If LCase(Left(ThisWorkbook.Name, 22)) = "ipc_chile_proyecciones" Then
        Set AbrirDestino = ThisWorkbook
        Exit Function
    End If
    ruta = carpeta & "\" & LIBRO_DESTINO
    nombre = Mid(ruta, InStrRev(ruta, "\") + 1)
    For Each wb In Workbooks
        If LCase(wb.Name) = LCase(nombre) Then
            Set AbrirDestino = wb
            Exit Function
        End If
    Next wb
    If Len(Dir(ruta)) = 0 Then FileCopy carpeta & "\" & LIBRO_NUEVO, ruta
    On Error GoTo Fallo
    Set AbrirDestino = Workbooks.Open(ruta, UpdateLinks:=0)
    If AbrirDestino.ReadOnly Then
        Aviso ruta & " está abierto por otra persona o es de solo lectura; no se actualizó." & vbCrLf & _
               "Los resultados quedaron en " & carpeta & "\" & LIBRO_NUEVO, vbExclamation, "Actualizar Proyección IPC"
        AbrirDestino.Close SaveChanges:=False
        Set AbrirDestino = Nothing
    End If
    Exit Function
Fallo:
    Aviso "No pude abrir " & ruta & ": " & Err.Description, vbCritical, "Actualizar Proyección IPC"
    Set AbrirDestino = Nothing
End Function

Private Sub PegarResultados(ByVal rutaNuevo As String, ByVal libro As Workbook)
    Dim src As Workbook, hs As Worksheet, hd As Worksheet
    Dim nf As Long, nc As Long, previo As Long, calc As Long

    calc = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Set src = Workbooks.Open(rutaNuevo, UpdateLinks:=0, ReadOnly:=True)

    ' primero se crean las hojas que falten, para que las fórmulas entre hojas encuentren sus referencias
    For Each hs In src.Worksheets
        If Not ExisteHoja(libro, hs.Name) Then
            libro.Worksheets.Add(After:=libro.Worksheets(libro.Worksheets.Count)).Name = hs.Name
        End If
    Next hs

    For Each hs In src.Worksheets
        Application.StatusBar = "Pegando hoja " & hs.Name & "..."
        Set hd = libro.Worksheets(hs.Name)
        With hs.UsedRange
            nf = .Row + .Rows.Count - 1
            nc = .Column + .Columns.Count - 1
        End With
        With hd.UsedRange
            previo = .Row + .Rows.Count - 1
        End With
        If previo > nf Then hd.Range(hd.Cells(nf + 1, 1), hd.Cells(previo, nc)).ClearContents
        ' fórmulas y valores (la propiedad Formula usa la sintaxis en inglés, igual en ambos libros)
        hd.Range(hd.Cells(1, 1), hd.Cells(nf, nc)).Formula = hs.Range(hs.Cells(1, 1), hs.Cells(nf, nc)).Formula
        ' formatos y anchos de columna
        hs.Range(hs.Cells(1, 1), hs.Cells(nf, nc)).Copy
        hd.Range("A1").PasteSpecial Paste:=xlPasteFormats
        hd.Range("A1").PasteSpecial Paste:=xlPasteColumnWidths
        Application.CutCopyMode = False
    Next hs

    src.Close SaveChanges:=False
    Application.Calculation = calc
    Application.Calculate
    Application.StatusBar = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

Private Sub RespaldarLibro(ByVal carpeta As String, ByVal libro As Workbook)
    Dim dirResp As String, nombre As String, ext As String
    dirResp = carpeta & "\Outputs\respaldo"
    CrearCarpeta dirResp
    nombre = libro.Name
    ext = Mid(nombre, InStrRev(nombre, "."))
    libro.SaveCopyAs dirResp & "\" & Left(nombre, InStrRev(nombre, ".") - 1) & "_" & _
                            Format(Now, "yyyymmdd_hhnn") & ext
End Sub

' ------------------------------------------------------------------------------------------------------
' Utilidades
' ------------------------------------------------------------------------------------------------------
Private Function CarpetaProyecto() As String
    Dim c As Variant, p As String
    If mCarpeta <> "" Then
        CarpetaProyecto = mCarpeta
        Exit Function
    End If
    For Each c In Array(Environ("PROYECCION_IPC_DIR"), ThisWorkbook.Path, Padre(ThisWorkbook.Path), _
                        Padre(Padre(ThisWorkbook.Path)), NombreGuardado())
        p = CStr(c)
        If p <> "" And Left(p, 4) <> "http" Then
            If Len(Dir(p & "\" & ARCHIVO_SCRIPT)) > 0 Then
                CarpetaProyecto = p
                Exit Function
            End If
        End If
    Next c
    ' no se encontró (p. ej. ruta de OneDrive como https://...): se pide una vez y se guarda en el libro
    With Application.FileDialog(4)                ' msoFileDialogFolderPicker
        .Title = "Elige la carpeta proyeccion_ipc (la que tiene Code, Inputs y Outputs)"
        If .Show <> -1 Then Exit Function
        p = .SelectedItems(1)
    End With
    If Len(Dir(p & "\" & ARCHIVO_SCRIPT)) = 0 Then
        MsgBox "En esa carpeta no está " & ARCHIVO_SCRIPT & ".", vbCritical, "Actualizar Proyección IPC"
        Exit Function
    End If
    On Error Resume Next
    ThisWorkbook.Names("CarpetaProyectoIPC").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="CarpetaProyectoIPC", RefersTo:="=""" & p & """", Visible:=False
    ThisWorkbook.Save                             ' para que el lanzador recuerde la carpeta
    CarpetaProyecto = p
End Function

Private Function NombreGuardado() As String
    On Error Resume Next
    NombreGuardado = Evaluate(ThisWorkbook.Names("CarpetaProyectoIPC").RefersTo)
End Function

Private Function Padre(ByVal ruta As String) As String
    If InStrRev(ruta, "\") > 0 Then Padre = Left(ruta, InStrRev(ruta, "\") - 1)
End Function

Private Sub CrearCarpeta(ByVal ruta As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If ruta = "" Or fso.FolderExists(ruta) Then Exit Sub
    CrearCarpeta fso.GetParentFolderName(ruta)
    fso.CreateFolder ruta
End Sub

Private Function ExisteHoja(ByVal libro As Workbook, ByVal nombre As String) As Boolean
    Dim h As Object
    On Error Resume Next
    Set h = libro.Worksheets(nombre)
    ExisteHoja = Not h Is Nothing
End Function

Private Function LeerUTF8(ByVal ruta As String) As String
    Dim s As Object
    Set s = CreateObject("ADODB.Stream")
    s.Type = 2
    s.Charset = "utf-8"
    s.Open
    s.LoadFromFile ruta
    LeerUTF8 = s.ReadText
    s.Close
End Function

Private Function CodificarURL(ByVal texto As String) As String
    CodificarURL = Application.WorksheetFunction.EncodeURL(texto)
End Function

Private Function PrimerCodigo(lineas() As String, ByVal tienda As String) As String
    Dim i As Long, archivo As String
    For i = 1 To UBound(lineas)
        If InStr(lineas(i), "\" & tienda & "_") > 0 Then
            archivo = Mid(lineas(i), InStrRev(lineas(i), "\") + 1)
            PrimerCodigo = Mid(archivo, Len(tienda) + 2)     ' p. ej. "11111.html"
            Exit Function
        End If
    Next i
End Function

Private Function UrlDeTipo(lineas() As String, ByVal tipo As String) As String
    Dim i As Long
    For i = 1 To UBound(lineas)
        If Left(lineas(i), Len(tipo) + 1) = tipo & ";" Then
            UrlDeTipo = Split(lineas(i), ";")(1)
            Exit Function
        End If
    Next i
End Function

Private Function UltimasLineas(ByVal ruta As String, ByVal n As Long) As String
    Dim texto As String, l() As String, i As Long, desde As Long, salida As String
    On Error GoTo Fin
    texto = LeerUTF8(ruta)
    l = Split(Replace(texto, vbCr, ""), vbLf)
    desde = UBound(l) - n
    If desde < 0 Then desde = 0
    For i = desde To UBound(l)
        If Trim(l(i)) <> "" Then salida = salida & l(i) & vbCrLf
    Next i
Fin:
    UltimasLineas = salida
End Function

' Descarga simple del IPC del INE (versión corregida de la macro original): baja el archivo a Inputs\INE.
Public Sub DescargarIPC_INE()
    Dim carpeta As String, url As String, destino As String
    carpeta = CarpetaProyecto()
    If carpeta = "" Then Exit Sub
    url = "https://www.ine.gob.cl/docs/default-source/%C3%ADndice-de-precios-al-consumidor/" & _
          "cuadros-estadisticos/base-anual-2023_100/series-de-tiempo/ipc-xls.xlsx"
    destino = carpeta & "\Inputs\INE\ipc_base2023.xlsx"
    If Descargar(url, destino, True) Then
        MsgBox "IPC descargado correctamente en:" & vbCrLf & destino, vbInformation
    Else
        MsgBox "No pude descargar el IPC del INE.", vbCritical
    End If
End Sub
