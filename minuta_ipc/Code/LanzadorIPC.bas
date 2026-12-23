Attribute VB_Name = "LanzadorIPC"
Option Explicit

' =====================================================================================================
' Lanzador IPC: Minuta IPC y Proyección IPC cuando el cortafuego no deja que Python descargue datos.
'
' Macros (botones):
'   ActualizarMinutaIPC       minuta_ipc\Code\minuta_ipc.py         (datos del INE del día 8 y la minuta)
'   ActualizarProyeccionIPC   proyeccion_ipc\Code\proyeccion_ipc.py (modelos y nowcast)
'   ActualizarMinutaENE       ene\Code\minuta_ene.py                (Encuesta Nacional de Empleo, INE)
'   ActualizarMinutaEOF       eof\Code\minuta_eof.py                (Encuesta de Operadores Financieros, BCCh)
'   ActualizarMinutaEEE       eee\Code\minuta_eee.py                (Encuesta de Expectativas Económicas, BCCh)
' También lo usa remuneraciones\Code\minuta_remuneraciones.py (cortafuego: descarga del INE y pegado en IRL_Base.xlsx)
' y chartpack_expectativas\Code\build_chartpack.py (series del BDE y GSCPI; pegado en Chartpack_Expectativas.xlsx).
' Y ene\Code\minuta_ene.py (Minuta ENE: descarga del INE y pegado en Base_ENE.xlsx; macro ActualizarMinutaENE).
' Y inflacion\Code\actualizar_senda_ipc_tpm.py (solo descarga del BDE; el pegado en Senda IPC y TPM.xlsx lo hace Python).
'
' El sitio www.bcentral.cl no entrega archivos a Excel (responde una página de bloqueo), solo a un navegador: las filas
' EDGE y EDGE_PAGINA del manifiesto (EOF y EEE) las baja Edge o Chrome oculto, manejado por esta macro.
'
' Cada una:
'   1. Descarga con Excel (MSXML2.XMLHTTP) todo lo que lista <proyecto>\Inputs\descargas_macro.csv (lo escribe el
'      script de Python en cada corrida).
'   2. Corre el script con --desde-macro (sin red). El script deja en <proyecto>\Outputs\temporal\pegar.txt
'      qué libro de resultados va en qué libro de trabajo (Base_IPC.xlsx).
'   3. Abre el libro de trabajo (Base_IPC.xlsx o Base_Proyecciones_IPC.xlsx; o usa el que esté abierto), guarda un respaldo en Outputs\respaldo\ (solo Base_Proyecciones_IPC) y pega hoja por hoja
'      (fórmulas y valores desde A1, sin formato: se respetan los colores del libro; solo el formato de número). Las hojas que no genera el script, y las columnas a la derecha de
'      lo que escribe, no se tocan. Guarda ese mismo libro (no lo reemplaza).
'
' También se puede correr sin abrir Excel: python minuta_ipc.py / proyeccion_ipc.py abren este lanzador en un
' Excel oculto cuando Python no tiene internet (función EjecutarDesdePython).
'
' Instalación (una vez): libro en blanco > Alt+F11 > Archivo > Importar archivo... > LanzadorIPC.bas > guardar como
' "Libro de Excel habilitado para macros" con el nombre Lanzador_IPC.xlsm en ...\General\10_Bases y Analisis\Local
' (común a todas las minutas: los scripts lo buscan en sus carpetas superiores y en esa ruta de OneDrive).
'
' Variables de entorno (opcionales):
'   BCCH_USER / BCCH_PASS   usuario y clave de la API de la BDE (series macro de la proyección).
'   BDE_TOKEN               API token de la BDE (URLs con {AUTH}; si no está, usuario y clave). Desde Python
'                           (EjecutarDesdePython) la credencial también puede llegar como argumento, sin guardarla.
'   PYTHON_IPC              ruta de python.exe si no está en las ubicaciones habituales de Anaconda.
' =====================================================================================================

Private Const MANIFIESTO As String = "Inputs\descargas_macro.csv"
Private Const LOG_PYTHON As String = "Outputs\temporal\log_macro.txt"
Private Const PEGAR As String = "Outputs\temporal\pegar.txt"
Private Const TITULO As String = "Lanzador IPC"

Private mSilencioso As Boolean, mMensajes As String, mPython As String, mMensajeDestino As String, mPaso As String
Private mAuthBDE As String   ' "token=..." o "user=...&pass=..." (codificado), entregado por Python

Public Sub ActualizarMinutaIPC()
    Actualizar "minuta_ipc", "minuta_ipc.py", "", ""
End Sub

Public Sub ActualizarProyeccionIPC()
    Actualizar "proyeccion_ipc", "proyeccion_ipc.py", "", ""
End Sub

Public Sub ActualizarMinutaENE()
    Actualizar "ene", "minuta_ene.py", "", ""
End Sub

Public Sub ActualizarMinutaEOF()
    Actualizar "eof", "minuta_eof.py", "", ""
End Sub

Public Sub ActualizarMinutaEEE()
    Actualizar "eee", "minuta_eee.py", "", ""
End Sub

' La llama Python (--via-excel): sin ventanas ni preguntas; devuelve los mensajes.
Public Function EjecutarDesdePython(ByVal carpeta As String, ByVal python As String, ByVal script As String, _
                                    Optional ByVal argumentos As String = "", _
                                    Optional ByVal credencialesBDE As String = "") As String
    mSilencioso = True
    mMensajes = ""
    mPython = python
    mAuthBDE = credencialesBDE
    On Error GoTo Fallo
    Actualizar "", script, carpeta, argumentos
    EjecutarDesdePython = mMensajes
    GoTo Fin
Fallo:
    EjecutarDesdePython = mMensajes & "ERROR en la macro (" & mPaso & "): " & Err.Description
Fin:
    mSilencioso = False
    mPython = ""
    mAuthBDE = ""
End Function

Private Sub Actualizar(ByVal proyecto As String, ByVal script As String, ByVal carpeta As String, _
                       ByVal argumentos As String)
    Dim resumen As String, codigo As Long, pegados As String

    If carpeta = "" Then carpeta = CarpetaProyecto(proyecto, script)
    If carpeta = "" Then Exit Sub

    If Not mSilencioso Then
        If MsgBox("Se descargarán los datos, se correrá " & script & " y se actualizará su libro de trabajo " & _
                  "(Base_IPC, o Base_Proyecciones_IPC con respaldo previo)." & vbCrLf & vbCrLf & "Carpeta: " & carpeta & vbCrLf & vbCrLf & _
                  "¿Continuar?", vbQuestion + vbOKCancel, TITULO) <> vbOK Then Exit Sub
    End If

    ' 1. Descargas
    mPaso = "descargas"
    resumen = DescargarTodo(carpeta)
    If Left(resumen, 6) = "ERROR:" Then
        Aviso Mid(resumen, 7), vbCritical
        Exit Sub
    End If

    ' 2. Python (sin red)
    mPaso = "correr Python"
    If Len(Dir(carpeta & "\" & PEGAR)) > 0 Then Kill carpeta & "\" & PEGAR
    Application.StatusBar = "Corriendo " & script & " (puede tardar unos minutos)..."
    codigo = CorrerPython(carpeta, script, argumentos)
    Application.StatusBar = False
    If codigo <> 0 Then
        Aviso "Python terminó con error (código " & codigo & ")." & vbCrLf & vbCrLf & _
              UltimasLineas(carpeta & "\" & LOG_PYTHON, 15) & vbCrLf & vbCrLf & _
              "Log completo: " & carpeta & "\" & LOG_PYTHON & vbCrLf & vbCrLf & resumen, vbCritical
        Exit Sub
    End If

    ' 3. Pegar en Base_IPC.xlsx
    mPaso = "pegar en Base_IPC"
    pegados = PegarSegunInstrucciones(carpeta)
    If Left(pegados, 6) = "ERROR:" Then
        Aviso Mid(pegados, 7) & vbCrLf & vbCrLf & resumen, vbExclamation
        Exit Sub
    End If

    Aviso "Actualización terminada (" & script & ")." & vbCrLf & vbCrLf & resumen & vbCrLf & pegados & vbCrLf & _
          UltimasLineas(carpeta & "\" & LOG_PYTHON, 6), vbInformation
End Sub

Private Function Aviso(ByVal texto As String, Optional ByVal estilo As Long = 0) As Long
    If mSilencioso Then
        mMensajes = mMensajes & texto & vbCrLf
        Aviso = vbOK
    Else
        Aviso = MsgBox(texto, estilo, TITULO)
    End If
End Function

' ------------------------------------------------------------------------------------------------------
' Descargas
' ------------------------------------------------------------------------------------------------------
Private Function DescargarTodo(ByVal carpeta As String) As String
    Dim texto As String, lineas() As String, campos() As String
    Dim i As Long, total As Long, n As Long
    Dim url As String, destino As String, tipo As String, fecha As String
    Dim usuario As String, clave As String
    Dim nIne As Long, okIne As Long, nBde As Long, okBde As Long, nSup As Long, okSup As Long
    Dim nArc As Long, okArc As Long, nNav As Long, okNav As Long, auth As String
    Dim tiendaCaida As String, tienda As String, archivo As String

    If Len(Dir(carpeta & "\" & MANIFIESTO)) = 0 Then
        DescargarTodo = "ERROR:No encuentro " & carpeta & "\" & MANIFIESTO & "." & vbCrLf & _
                        "Viene con el código; si falta, corre una vez el script de Python para generarlo."
        Exit Function
    End If
    texto = LeerUTF8(carpeta & "\" & MANIFIESTO)
    lineas = Split(Replace(texto, vbCr, ""), vbLf)
    fecha = Format(Date, "yyyy-mm-dd")
    usuario = Environ("BCCH_USER")
    clave = Environ("BCCH_PASS")
    ' credencial para URLs con {AUTH}: la que entrega Python; si no, BDE_TOKEN; si no, usuario y clave
    auth = mAuthBDE
    If auth = "" And Environ("BDE_TOKEN") <> "" Then auth = "token=" & CodificarURL(Environ("BDE_TOKEN"))
    If auth = "" And Environ("BCCH_API_token") <> "" Then auth = "token=" & CodificarURL(Environ("BCCH_API_token"))
    If auth = "" And usuario <> "" And clave <> "" Then auth = "user=" & CodificarURL(usuario) & "&pass=" & CodificarURL(clave)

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
        n = n + 1
        Application.StatusBar = "Descargando " & n & " de " & total & " (" & tipo & ")..."
        DoEvents

        Select Case tipo
            Case "INE"
                nIne = nIne + 1
                If Descargar(url, destino, True) Then okIne = okIne + 1
            Case "BDE"
                nBde = nBde + 1
                If InStr(url, "{AUTH}") > 0 Then
                    If auth <> "" Then
                        If Descargar(Replace(url, "{AUTH}", auth), destino, False) Then okBde = okBde + 1
                    End If
                ElseIf usuario <> "" And clave <> "" Then
                    url = Replace(Replace(url, "{USER}", CodificarURL(usuario)), "{PASS}", CodificarURL(clave))
                    If Descargar(url, destino, False) Then okBde = okBde + 1
                End If
            Case "ARCHIVO"                              ' cualquier archivo (sin revisar que sea un .xlsx)
                nArc = nArc + 1
                If Descargar(url, destino, False) Then okArc = okArc + 1
            Case "EDGE", "EDGE_PAGINA"                  ' Banco Central: planilla o página con los enlaces
                nNav = nNav + 1
                If DescargarConNavegador(url, destino, tipo = "EDGE_PAGINA") Then okNav = okNav + 1
            Case "SUPER"
                nSup = nSup + 1
                archivo = Mid(destino, InStrRev(destino, "\") + 1)
                tienda = Split(archivo, "_")(0)
                If InStr(tiendaCaida, "|" & tienda & "|") = 0 Then
                    If Descargar(url, destino, False) Then
                        okSup = okSup + 1
                    ElseIf archivo = tienda & "_" & PrimerCodigo(lineas, tienda) Then
                        tiendaCaida = tiendaCaida & "|" & tienda & "|"   ' si la primera búsqueda falla, se salta la tienda
                    End If
                End If
        End Select
Siguiente:
    Next i
    Application.StatusBar = False

    If nIne > 0 And okIne = 0 Then
        DescargarTodo = "ERROR:No pude descargar ningún archivo del INE (" & nIne & " intentos)." & vbCrLf & _
                        "Revisa la conexión o abre en el navegador:" & vbCrLf & UrlDeTipo(lineas, "INE")
        Exit Function
    End If
    If nIne > 0 Then DescargarTodo = "INE: " & okIne & " de " & nIne & " archivos."
    If nBde > 0 Then
        DescargarTodo = DescargarTodo & vbCrLf & IIf(okBde = 0 And auth = "" And (usuario = "" Or clave = ""), _
                        "BDE: sin credenciales (BDE_TOKEN o BCCH_USER / BCCH_PASS), se usan las series anteriores.", _
                        "BDE: " & okBde & " de " & nBde & " series.")
    End If
    If nArc > 0 Then DescargarTodo = DescargarTodo & vbCrLf & "Otros archivos: " & okArc & " de " & nArc & "."
    If nNav > 0 Then DescargarTodo = DescargarTodo & vbCrLf & "Banco Central (Edge): " & okNav & " de " & nNav & "."
    If nSup > 0 Then DescargarTodo = DescargarTodo & vbCrLf & "Supermercados: " & okSup & " de " & nSup & " páginas."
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

' Banco Central: Edge (o Chrome) oculto. No abre ventanas ni pide nada.
Private Function DescargarConNavegador(ByVal url As String, ByVal destino As String, ByVal esPagina As Boolean) As Boolean
    Dim candidatos As Variant, c As Variant
    candidatos = Array(Environ("ProgramFiles(x86)") & "\Microsoft\Edge\Application\msedge.exe", _
                       Environ("ProgramFiles") & "\Microsoft\Edge\Application\msedge.exe", _
                       Environ("LOCALAPPDATA") & "\Microsoft\Edge\Application\msedge.exe", _
                       Environ("ProgramFiles") & "\Google\Chrome\Application\chrome.exe", _
                       Environ("ProgramFiles(x86)") & "\Google\Chrome\Application\chrome.exe", _
                       Environ("LOCALAPPDATA") & "\Google\Chrome\Application\chrome.exe")
    For Each c In candidatos
        If Len(Dir(CStr(c))) > 0 Then
            If ConNavegador(CStr(c), url, destino, esPagina) Then
                DescargarConNavegador = True
                Exit Function
            End If
        End If
    Next c
End Function

Private Function ConNavegador(ByVal exe As String, ByVal url As String, ByVal destino As String, _
                              ByVal esPagina As Boolean) As Boolean
    Const ESPERA As Long = 60                       ' segundos como máximo
    Dim fso As Object, sh As Object, proceso As Object, f As Object, archivo As Object
    Dim perfil As String, bajada As String, pagina As String, cmd As String
    Dim limite As Date, tamano As Double, antes As Double, listo As String

    On Error GoTo Fin
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set sh = CreateObject("WScript.Shell")
    ' perfil temporal con su propia carpeta de descargas: no toca el Edge abierto ni la carpeta Descargas
    perfil = fso.GetSpecialFolder(2).Path & "\bcch_" & fso.GetBaseName(fso.GetTempName)
    bajada = perfil & "\bajada"
    pagina = perfil & "\pagina.html"
    CrearCarpeta perfil & "\Default"
    CrearCarpeta bajada
    CrearCarpeta fso.GetParentFolderName(destino)
    Set f = fso.CreateTextFile(perfil & "\Default\Preferences", True, False)
    f.Write "{""download"":{""default_directory"":""" & TextoJSON(bajada) & _
            """,""prompt_for_download"":false,""directory_upgrade"":true}}"
    f.Close

    cmd = """" & exe & """ --headless=new --disable-gpu --no-first-run --no-default-browser-check" & _
          " --user-data-dir=""" & perfil & """"
    limite = Now + ESPERA / 86400#
    If esPagina Then
        cmd = "cmd /c """ & cmd & " --virtual-time-budget=20000 --dump-dom """ & url & """ > """ & pagina & """"""
        sh.Run cmd, 0, False
        Do While Now < limite And listo = ""
            Pausa
            If PaginaCompleta(pagina) Then listo = pagina
        Loop
    Else
        Set proceso = sh.Exec(cmd & " """ & url & """")
        antes = -1
        Do While Now < limite And listo = ""
            Pausa
            For Each archivo In fso.GetFolder(bajada).Files
                If LCase(Left(fso.GetExtensionName(archivo.Name), 3)) = "xls" Then
                    tamano = archivo.Size
                    If tamano > 10000 And tamano = antes Then listo = archivo.Path
                    antes = tamano
                End If
            Next archivo
        Loop
    End If
    If listo <> "" Then
        fso.CopyFile listo, destino, True
        ConNavegador = True
    End If
Fin:
    On Error Resume Next
    If Not proceso Is Nothing Then
        If proceso.Status = 0 Then proceso.Terminate
        Pausa
    End If
    fso.DeleteFolder perfil, True
    On Error GoTo 0
End Function

Private Sub Pausa()
    DoEvents
    Application.Wait Now + 1 / 86400#
End Sub

Private Function PaginaCompleta(ByVal ruta As String) As Boolean
    Dim texto As String
    On Error GoTo Fin                               ' mientras Edge la escribe puede estar bloqueada
    If Len(Dir(ruta)) = 0 Then Exit Function
    If FileLen(ruta) = 0 Then Exit Function
    texto = LeerUTF8(ruta)
    PaginaCompleta = InStr(texto, "/documents/") > 0 And InStr(1, texto, "</html>", vbTextCompare) > 0
Fin:
End Function

Private Function TextoJSON(ByVal texto As String) As String
    ' barras y tildes de la ruta, en ASCII
    Dim i As Long, c As String, n As Long
    For i = 1 To Len(texto)
        c = Mid(texto, i, 1)
        n = AscW(c)
        If n < 0 Then n = n + 65536
        If c = "\" Or c = """" Then
            TextoJSON = TextoJSON & "\" & c
        ElseIf n < 32 Or n > 126 Then
            TextoJSON = TextoJSON & "\u" & Right("0000" & Hex(n), 4)
        Else
            TextoJSON = TextoJSON & c
        End If
    Next i
End Function

' ------------------------------------------------------------------------------------------------------
' Python
' ------------------------------------------------------------------------------------------------------
Private Function CorrerPython(ByVal carpeta As String, ByVal script As String, ByVal argumentos As String) As Long
    Dim exe As String, cmd As String, logf As String
    exe = IIf(mPython <> "", mPython, BuscarPython())
    logf = carpeta & "\" & LOG_PYTHON
    CrearCarpeta Left(logf, InStrRev(logf, "\") - 1)
    ' -X utf8: la consola de Windows no tiene los caracteres de los mensajes del script
    cmd = "cmd /c """ & IIf(InStr(exe, "\") > 0, """" & exe & """", exe) & " -X utf8 """ & _
          carpeta & "\Code\" & script & """ --desde-macro " & argumentos & " > """ & logf & """ 2>&1"""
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
' Pegar resultados en Base_IPC.xlsx
' ------------------------------------------------------------------------------------------------------
Private Function PegarSegunInstrucciones(ByVal carpeta As String) As String
    ' pegar.txt (lo escribe Python): una línea por libro, "libro de resultados;libro de trabajo;modo", con modo
    ' "hojas" (hojas completas desde A1) o "celdas" (solo las celdas de cada mes y código; Indices y Productos)
    Dim lineas() As String, campos() As String, i As Long, destino As Workbook, abierto As Boolean, salida As String
    If Len(Dir(carpeta & "\" & PEGAR)) = 0 Then
        PegarSegunInstrucciones = "ERROR:Python no dejó " & carpeta & "\" & PEGAR & "; no se pegó nada."
        Exit Function
    End If
    lineas = Split(Replace(LeerUTF8(carpeta & "\" & PEGAR), vbCr, ""), vbLf)
    For i = 0 To UBound(lineas)
        campos = Split(lineas(i), ";")
        If UBound(campos) >= 1 Then
            mPaso = "abrir " & campos(1)
            Set destino = AbrirDestino(campos(1), campos(0), abierto)
            If destino Is Nothing Then
                PegarSegunInstrucciones = "ERROR:" & mMensajeDestino & vbCrLf & "Los resultados quedaron en " & campos(0)
                Exit Function
            End If
            If LCase(destino.Name) <> "base_ipc.xlsx" And LCase(destino.Name) <> "irl_base.xlsx" And _
               LCase(destino.Name) <> "chartpack_expectativas.xlsx" And LCase(destino.Name) <> "base_ene.xlsx" Then   ' bases de las minutas y del chartpack sin respaldo
                mPaso = "respaldo de " & destino.Name
                RespaldarLibro destino, Padre(campos(1))
            End If
            If UBound(campos) >= 2 Then
                If Trim(campos(2)) = "celdas" Then
                    mPaso = "actualizar celdas en " & destino.Name
                    ActualizarCeldas campos(0), destino
                Else
                    mPaso = "pegar hojas en " & destino.Name
                    PegarResultados campos(0), destino
                End If
            Else
                mPaso = "pegar hojas en " & destino.Name
                PegarResultados campos(0), destino
            End If
            mPaso = "guardar " & destino.Name
            destino.Save
            If mSilencioso And Not abierto Then
                destino.Close SaveChanges:=False                  ' ya se guardó; Excel corre oculto
            ElseIf Not mSilencioso Then
                destino.Activate
            End If
            salida = salida & "Actualizado: " & campos(1) & vbCrLf
        End If
    Next i
    PegarSegunInstrucciones = salida
End Function

Private Function AbrirDestino(ByVal ruta As String, ByVal rutaNuevo As String, ByRef yaAbierto As Boolean) As Workbook
    ' Usa el libro si ya está abierto; si no existe, se crea copiando el de resultados.
    Dim wb As Workbook, nombre As String
    mMensajeDestino = ""
    yaAbierto = False
    nombre = Mid(ruta, InStrRev(ruta, "\") + 1)
    For Each wb In Workbooks
        If LCase(wb.Name) = LCase(nombre) Then
            Set AbrirDestino = wb
            yaAbierto = True
            Exit Function
        End If
    Next wb
    If Len(Dir(ruta)) = 0 Then
        CrearCarpeta Left(ruta, InStrRev(ruta, "\") - 1)
        FileCopy rutaNuevo, ruta
    End If
    On Error GoTo Fallo
    Set AbrirDestino = Workbooks.Open(ruta, UpdateLinks:=0)
    If AbrirDestino.ReadOnly Then
        mMensajeDestino = ruta & " está abierto por otra persona o es de solo lectura; no se actualizó."
        AbrirDestino.Close SaveChanges:=False
        Set AbrirDestino = Nothing
    End If
    Exit Function
Fallo:
    mMensajeDestino = "No pude abrir " & ruta & ": " & Err.Description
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
    Dim nuevas As String, j As Long, fmt As String
    For Each hs In src.Worksheets
        If Not ExisteHoja(libro, hs.Name) Then
            libro.Worksheets.Add(After:=libro.Worksheets(libro.Worksheets.Count)).Name = hs.Name
            nuevas = nuevas & "|" & hs.Name & "|"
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
        ' las celdas del usuario que apuntan a su hoja MEPCO se conservan (no se reemplazan por las del script)
        Dim fNueva As Variant
        fNueva = FormulasConTexto(hs.Range(hs.Cells(1, 1), hs.Cells(nf, nc)))
        If InStr(nuevas, "|" & hs.Name & "|") = 0 Then ConservarFormulasUsuario fNueva, hd.Range(hd.Cells(1, 1), hd.Cells(nf, nc))
        hd.Range(hd.Cells(1, 1), hd.Cells(nf, nc)).Formula = fNueva
        If InStr(nuevas, "|" & hs.Name & "|") > 0 Then
            ' hoja nueva: formatos y anchos del libro de resultados
            hs.Range(hs.Cells(1, 1), hs.Cells(nf, nc)).Copy
            hd.Range("A1").PasteSpecial Paste:=xlPasteFormats
            hd.Range("A1").PasteSpecial Paste:=xlPasteColumnWidths
            Application.CutCopyMode = False
        Else
            ' hoja existente: sin formato (se respetan colores, fuentes y anchos); solo el formato de número
            For j = 1 To nc
                fmt = hs.Cells(1, j).NumberFormat
                If fmt <> "General" Then hd.Cells(1, j).NumberFormat = fmt
                If nf > 1 Then
                    fmt = hs.Cells(2, j).NumberFormat
                    If fmt <> "General" Then hd.Range(hd.Cells(2, j), hd.Cells(nf, j)).NumberFormat = fmt
                End If
            Next j
        End If
    Next hs

    src.Close SaveChanges:=False
    Application.Calculation = calc
    Application.Calculate
    Application.StatusBar = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

Private Sub ConservarFormulasUsuario(ByRef f As Variant, ByVal rango As Range)
    ' Deja en f las fórmulas del libro de trabajo que apuntan a la hoja MEPCO (las mantiene el usuario).
    Dim prev As Variant, i As Long, j As Long
    If rango.Cells.Count = 1 Then
        ReDim prev(1 To 1, 1 To 1): prev(1, 1) = rango.Formula
    Else
        prev = rango.Formula
    End If
    For i = 1 To UBound(f, 1)
        For j = 1 To UBound(f, 2)
            If Left(prev(i, j), 1) = "=" And InStr(1, prev(i, j), "MEPCO", vbTextCompare) > 0 Then f(i, j) = prev(i, j)
        Next j
    Next i
End Sub

Private Function FormulasConTexto(ByVal rango As Range) As Variant
    ' Fórmulas del rango, con los textos marcados con ' para que Excel no los convierta (p. ej. "2026-11" en fecha).
    Dim f As Variant, v As Variant, i As Long, j As Long
    If rango.Cells.Count = 1 Then
        ReDim f(1 To 1, 1 To 1): ReDim v(1 To 1, 1 To 1)
        f(1, 1) = rango.Formula: v(1, 1) = rango.Value
    Else
        f = rango.Formula: v = rango.Value
    End If
    For i = 1 To UBound(f, 1)
        For j = 1 To UBound(f, 2)
            If VarType(v(i, j)) = vbString And Left(f(i, j), 1) <> "=" And f(i, j) <> "" Then f(i, j) = "'" & f(i, j)
        Next j
    Next i
    FormulasConTexto = f
End Function

Private Function Clave(ByVal v As Variant) As String
    ' Clave comparable de un mes o código: fechas como AAAA-MM; números enteros sin decimales.
    If VarType(v) = vbDate Then
        Clave = Format(v, "yyyy-mm")
    ElseIf IsNumeric(v) And VarType(v) <> vbString Then
        Clave = CStr(CDbl(v))
    Else
        Clave = Trim(CStr(v))
    End If
End Function

Private Sub ActualizarCeldas(ByVal rutaNuevo As String, ByVal libro As Workbook)
    ' Cada hoja de rutaNuevo trae meses en la fila 1 (desde B) y códigos en la columna A. Se escribe cada valor en la
    ' hoja del mismo nombre del libro, en la celda cuyo mes (fila 1) y código (columna A) coinciden; se reemplazan
    ' las fórmulas de esos meses. Solo valores: no se tocan formatos ni nada más.
    Dim src As Workbook, hs As Worksheet, hd As Worksheet, calc As Long
    Dim nfS As Long, ncS As Long, ncD As Long, nfD As Long, j As Long, i As Long, jd As Variant, id As Variant
    Dim cab As Object, cod As Object, v As Variant, k As Variant

    calc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Set src = Workbooks.Open(rutaNuevo, UpdateLinks:=0, ReadOnly:=True)
    For Each hs In src.Worksheets
        If ExisteHoja(libro, hs.Name) Then
            Application.StatusBar = "Actualizando " & hs.Name & "..."
            Set hd = libro.Worksheets(hs.Name)
            nfS = hs.Cells(hs.Rows.Count, 1).End(xlUp).Row
            ncS = hs.Cells(1, hs.Columns.Count).End(xlToLeft).Column
            nfD = hd.Cells(hd.Rows.Count, 1).End(xlUp).Row
            ncD = hd.Cells(1, hd.Columns.Count).End(xlToLeft).Column
            Set cab = CreateObject("Scripting.Dictionary")
            Set cod = CreateObject("Scripting.Dictionary")
            For j = 1 To ncD
                k = Clave(hd.Cells(1, j).Value)
                If Not cab.Exists(k) Then cab.Add k, j
            Next j
            For i = 2 To nfD
                k = Clave(hd.Cells(i, 1).Value)
                If k <> "" And Not cod.Exists(k) Then cod.Add k, i
            Next i
            For j = 2 To ncS
                k = Clave(hs.Cells(1, j).Value)
                If cab.Exists(k) Then
                    jd = cab(k)
                    If jd > 2 Then
                        For i = 2 To nfS
                            v = hs.Cells(i, j).Value
                            k = Clave(hs.Cells(i, 1).Value)
                            If Not IsEmpty(v) And cod.Exists(k) Then
                                id = cod(k)
                                hd.Cells(id, jd).Value = v
                            End If
                        Next i
                    End If
                End If
            Next j
        Else
            Aviso "Base_IPC.xlsx no tiene la hoja " & hs.Name & "; se omite (corre la proyección para crearla)."
        End If
    Next hs
    src.Close SaveChanges:=False
    Application.Calculation = calc
    Application.Calculate
    Application.StatusBar = False
    Application.ScreenUpdating = True
End Sub

Private Sub RespaldarLibro(ByVal libro As Workbook, ByVal carpetaLocal As String)
    ' carpetaLocal: ruta C:\... del libro (en carpetas sincronizadas de SharePoint/OneDrive, libro.Path es https://...)
    Dim dirResp As String, nombre As String, ext As String
    dirResp = carpetaLocal & "\respaldo"
    CrearCarpeta dirResp
    nombre = libro.Name
    ext = Mid(nombre, InStrRev(nombre, "."))
    libro.SaveCopyAs dirResp & "\" & Left(nombre, InStrRev(nombre, ".") - 1) & "_" & _
                     Format(Now, "yyyymmdd_hhnn") & ext
End Sub

' ------------------------------------------------------------------------------------------------------
' Utilidades
' ------------------------------------------------------------------------------------------------------
Private Function CarpetaProyecto(ByVal proyecto As String, ByVal script As String) As String
    ' Busca <proyecto>\Code\<script> junto al lanzador, en su carpeta madre o en la carpeta guardada.
    Dim raiz As Variant, sub_ As Variant, p As String
    For Each raiz In Array(ThisWorkbook.Path, Padre(ThisWorkbook.Path), Padre(Padre(ThisWorkbook.Path)), _
                           NombreGuardado("Carpeta_" & proyecto))
        For Each sub_ In Array("", "\" & proyecto)
            p = CStr(raiz) & sub_
            If CStr(raiz) <> "" And Left(p, 4) <> "http" Then
                If Len(Dir(p & "\Code\" & script)) > 0 Then
                    CarpetaProyecto = p
                    Exit Function
                End If
            End If
        Next sub_
    Next raiz
    If mSilencioso Then Exit Function
    ' no se encontró (p. ej. ruta de OneDrive como https://...): se pide una vez y se guarda en el lanzador
    With Application.FileDialog(4)                ' msoFileDialogFolderPicker
        .Title = "Elige la carpeta " & proyecto & " (la que tiene Code, Inputs y Outputs)"
        If .Show <> -1 Then Exit Function
        p = .SelectedItems(1)
    End With
    If Len(Dir(p & "\Code\" & script)) = 0 Then
        MsgBox "En esa carpeta no está Code\" & script & ".", vbCritical, TITULO
        Exit Function
    End If
    On Error Resume Next
    ThisWorkbook.Names("Carpeta_" & proyecto).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="Carpeta_" & proyecto, RefersTo:="=""" & p & """", Visible:=False
    ThisWorkbook.Save                             ' para que el lanzador recuerde la carpeta
    CarpetaProyecto = p
End Function

Private Function NombreGuardado(ByVal nombre As String) As String
    On Error Resume Next
    NombreGuardado = Evaluate(ThisWorkbook.Names(nombre).RefersTo)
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
