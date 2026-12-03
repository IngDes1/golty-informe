Attribute VB_Name = "modInformeGitHub"
'==========================================================================================
'  PUBLICAR INFORME GOLTY EN GITHUB
'  Lee las hojas de este libro (PORTADA, PRO-<MES>, SEGUNDAS, IFAS ADELANTADOS...) y sube sus
'  valores a GitHub como datos/AAAA-MM.json. GitHub Actions genera el informe y lo publica en
'  GitHub Pages en 1 o 2 minutos.
'
'  Macros disponibles (Alt + F8):
'    PublicarInforme   -> publica ahora (es la que usa el botón)
'    ConfigurarToken   -> guarda el token de GitHub en este computador
'    BorrarToken       -> borra el token de este computador
'    InstalarBoton     -> crea el botón "Publicar informe" en la hoja PORTADA
'
'  El token NO se guarda en el Excel: queda en el registro de Windows del usuario que lo
'  configura (HKEY_CURRENT_USER\Software\VB and VBA Program Settings\GoltyInformeGitHub).
'==========================================================================================
Option Explicit

' ------------------------------- CONFIGURACIÓN ------------------------------------------
Private Const GITHUB_USUARIO As String = "IngDes1"         ' usuario u organización dueña del repositorio
Private Const GITHUB_REPO As String = "golty-informe"      ' nombre del repositorio
Private Const GITHUB_RAMA As String = "main"
Private Const CARPETA_DATOS As String = "datos"
Private Const PUBLICAR_AL_GUARDAR As Boolean = True        ' False = solo con el botón
Private Const MINUTOS_ENTRE_PUBLICACIONES As Double = 5    ' con autoguardado, publica como máximo cada X minutos
Private Const HOJA_BOTON As String = "PORTADA"
' -----------------------------------------------------------------------------------------

Private Const CLAVE_REG As String = "GoltyInformeGitHub"
Private mUltima As Date          ' hora de la última publicación correcta
Private mProgramada As Date      ' publicación pendiente (por el límite de minutos)

'=========================================================================================
'  MACROS PÚBLICAS
'=========================================================================================
Public Sub PublicarInforme()
    Publicar True
End Sub

Public Sub ConfigurarToken()
    Dim t As String
    t = InputBox("Pegue el token de GitHub del usuario " & GITHUB_USUARIO & "." & vbCrLf & vbCrLf & _
                 "Debe ser un token 'fine-grained' con acceso al repositorio " & GITHUB_REPO & _
                 " y permiso 'Contents: Read and write'." & vbCrLf & vbCrLf & _
                 "Se guarda solo en este computador, no dentro del Excel.", "Token de GitHub")
    t = Trim$(t)
    If Len(t) = 0 Then Exit Sub
    SaveSetting CLAVE_REG, "GitHub", "Token", t
    MsgBox "Token guardado en este computador." & vbCrLf & _
           "Pulse 'Publicar informe' para probar la conexión.", vbInformation, "Informe Golty"
End Sub

Public Sub BorrarToken()
    On Error Resume Next
    DeleteSetting CLAVE_REG, "GitHub", "Token"
    On Error GoTo 0
    MsgBox "Se borró el token de este computador.", vbInformation, "Informe Golty"
End Sub

Public Sub InstalarBoton()
    Dim ws As Worksheet, s As Shape, celda As Range
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_BOTON)
    On Error GoTo 0
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets(1)
    On Error Resume Next
    ws.Shapes("btnPublicarInforme").Delete
    On Error GoTo 0
    Set celda = ws.Range("H2")
    Set s = ws.Shapes.AddShape(5, celda.Left, celda.Top, 170, 34)   ' 5 = rectángulo redondeado
    With s
        .Name = "btnPublicarInforme"
        .Fill.ForeColor.RGB = RGB(241, 86, 63)                         ' Pantone #F1563F
        .Line.Visible = False
        .TextFrame2.TextRange.Text = "Publicar informe"
        .TextFrame2.TextRange.Font.Bold = True
        .TextFrame2.TextRange.Font.Size = 12
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.ParagraphFormat.Alignment = 2           ' centrado
        .TextFrame2.VerticalAnchor = 3                                 ' centrado vertical
        .Placement = 3                                                 ' no se mueve con las celdas
        .OnAction = "PublicarInforme"
    End With
    MsgBox "Botón creado en la hoja " & ws.Name & ". Puede moverlo con clic derecho > arrastrar.", vbInformation, "Informe Golty"
End Sub

'=========================================================================================
'  LLAMADAS DESDE ThisWorkbook
'=========================================================================================
Public Sub AlGuardar()
    If Not PUBLICAR_AL_GUARDAR Then Exit Sub
    If Len(TokenGuardado()) = 0 Then Exit Sub
    If mUltima = 0 Or (Now - mUltima) >= MINUTOS_ENTRE_PUBLICACIONES / 1440 Then
        Publicar False
    ElseIf mProgramada = 0 Then
        mProgramada = mUltima + MINUTOS_ENTRE_PUBLICACIONES / 1440
        On Error Resume Next
        Application.OnTime mProgramada, "'" & ThisWorkbook.Name & "'!PublicacionProgramada"
        On Error GoTo 0
    End If
End Sub

Public Sub AlCerrar()
    If mProgramada <> 0 Then
        On Error Resume Next
        Application.OnTime mProgramada, "'" & ThisWorkbook.Name & "'!PublicacionProgramada", , False
        On Error GoTo 0
        mProgramada = 0
        Publicar False                 ' publica lo pendiente antes de cerrar
    End If
End Sub

Public Sub PublicacionProgramada()
    mProgramada = 0
    Publicar False
End Sub

Public Sub LimpiarBarraEstado()
    Application.StatusBar = False
End Sub

'=========================================================================================
'  PUBLICACIÓN
'=========================================================================================
Private Sub Publicar(ByVal conMensajes As Boolean)
    Dim tk As String, clave As String, json As String, ruta As String, msg As String
    Dim estado As Long, intento As Integer
    On Error GoTo Fallo

    tk = TokenGuardado()
    If Len(tk) = 0 Then
        If Not conMensajes Then Exit Sub
        ConfigurarToken
        tk = TokenGuardado()
        If Len(tk) = 0 Then Exit Sub
    End If

    clave = ClaveMes()
    If Len(clave) = 0 Then Err.Raise vbObjectError + 1, , _
        "No se pudo identificar el mes. El título de la hoja PORTADA (celda A1) debe incluir el mes y el año, " & _
        "por ejemplo 'PRODUCCIÓN NACIONAL GOLTY - DICIEMBRE 2026'."

    Application.StatusBar = "Informe Golty: leyendo el libro..."
    json = ExportarLibro()
    ruta = CARPETA_DATOS & "/" & clave & ".json"

    Application.StatusBar = "Informe Golty: publicando en GitHub..."
    For intento = 1 To 2                ' un reintento si alguien publicó al mismo tiempo (409)
        estado = SubirArchivo(ruta, json, "Datos " & clave & " desde Excel (" & Application.UserName & ")", tk, msg)
        If estado <> 409 Then Exit For
    Next intento

    Select Case estado
        Case 200, 201, 0                ' 0 = sin cambios desde la última publicación
            mUltima = Now
            If estado = 0 Then
                Application.StatusBar = "Informe Golty: sin cambios que publicar (" & Format$(Now, "hh:mm") & ")."
            Else
                Application.StatusBar = "Informe Golty: publicado a las " & Format$(Now, "hh:mm") & ". La página se actualiza en 1 o 2 minutos."
            End If
            Application.OnTime Now + TimeSerial(0, 0, 10), "'" & ThisWorkbook.Name & "'!LimpiarBarraEstado"
            If conMensajes Then
                MsgBox IIf(estado = 0, "Los datos no cambiaron desde la última publicación.", _
                       "Informe publicado." & vbCrLf & "La página se actualiza en 1 o 2 minutos:") & vbCrLf & vbCrLf & _
                       "https://" & LCase$(GITHUB_USUARIO) & ".github.io/" & GITHUB_REPO & "/", vbInformation, "Informe Golty"
            End If
        Case Else
            Err.Raise vbObjectError + 2, , DescribirError(estado, msg)
    End Select
    Exit Sub

Fallo:
    Application.StatusBar = False
    If conMensajes Then
        MsgBox "No se pudo publicar el informe." & vbCrLf & vbCrLf & Err.Description, vbExclamation, "Informe Golty"
    Else
        Application.StatusBar = "Informe Golty: no se publicó (" & Left$(Err.Description, 120) & ")"
        On Error Resume Next
        Application.OnTime Now + TimeSerial(0, 0, 20), "'" & ThisWorkbook.Name & "'!LimpiarBarraEstado"
    End If
End Sub

Private Function DescribirError(ByVal estado As Long, ByVal resp As String) As String
    Select Case estado
        Case -1: DescribirError = "Sin conexión con GitHub. Revise internet o el proxy de la empresa." & vbCrLf & resp
        Case 401: DescribirError = "GitHub rechazó el token (401): está mal copiado o venció. Ejecute ConfigurarToken con un token nuevo."
        Case 403: DescribirError = "El token no tiene permiso de escritura (403). Debe tener 'Contents: Read and write' sobre " & GITHUB_USUARIO & "/" & GITHUB_REPO & "."
        Case 404: DescribirError = "No se encontró el repositorio " & GITHUB_USUARIO & "/" & GITHUB_REPO & " (404), o el token no tiene acceso a él."
        Case 409, 422: DescribirError = "GitHub rechazó la actualización (" & estado & "). Intente de nuevo en un momento."
        Case Else: DescribirError = "GitHub respondió " & estado & "." & vbCrLf & Left$(resp, 300)
    End Select
End Function

Private Function TokenGuardado() As String
    TokenGuardado = GetSetting(CLAVE_REG, "GitHub", "Token", "")
End Function

'=========================================================================================
'  MES DEL LIBRO (AAAA-MM) a partir del título de PORTADA o de los nombres de hoja
'=========================================================================================
Private Function ClaveMes() As String
    Dim meses As Variant, t As String, i As Integer, mes As Integer, anio As Integer, ws As Worksheet, p As Long
    meses = Array("ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", _
                  "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE")
    On Error Resume Next
    t = UCase$(CStr(ThisWorkbook.Worksheets("PORTADA").Range("A1").Value))
    On Error GoTo 0
    For i = 0 To 11
        If InStr(1, t, meses(i), vbTextCompare) > 0 Then mes = i + 1: Exit For
    Next i
    If mes = 0 Then
        If InStr(1, t, "SETIEMBRE", vbTextCompare) > 0 Then mes = 9
    End If
    If mes = 0 Then                      ' respaldo: hoja "PRO- <MES>"
        For Each ws In ThisWorkbook.Worksheets
            If UCase$(Left$(ws.Name, 3)) = "PRO" Then
                For i = 0 To 11
                    If InStr(1, ws.Name, meses(i), vbTextCompare) > 0 Then mes = i + 1: Exit For
                Next i
            End If
            If mes > 0 Then Exit For
        Next ws
    End If
    For p = 1 To Len(t) - 3              ' año: primer "20xx" del título
        If Mid$(t, p, 2) = "20" And IsNumeric(Mid$(t, p, 4)) Then
            If InStr(Mid$(t, p, 4), ",") = 0 And InStr(Mid$(t, p, 4), ".") = 0 Then anio = CInt(Mid$(t, p, 4)): Exit For
        End If
    Next p
    If anio = 0 Then anio = Year(Date)
    If mes = 0 Then ClaveMes = "" Else ClaveMes = anio & "-" & Format$(mes, "00")
End Function

'=========================================================================================
'  EXPORTAR LOS VALORES DEL LIBRO A JSON (solo caracteres ASCII; acentos como \uXXXX)
'=========================================================================================
Private Function ExportarLibro() As String
    Dim ws As Worksheet, partes() As String, n As Long
    ReDim partes(0 To ThisWorkbook.Worksheets.Count - 1)
    For Each ws In ThisWorkbook.Worksheets
        partes(n) = ExportarHoja(ws)
        n = n + 1
    Next ws
    ExportarLibro = "{""formato"":""golty-volcado-1""," & _
                    """archivo"":" & Q(ThisWorkbook.Name) & "," & _
                    """publicadoPor"":" & Q(Application.UserName) & "," & _
                    """hojas"":[" & Join(partes, ",") & "]}"
End Function

Private Function ExportarHoja(ByVal ws As Worksheet) As String
    Dim rng As Range, v As Variant, filas() As String, celdas() As String
    Dim r As Long, c As Long, nf As Long, nc As Long
    Set rng = ws.UsedRange
    If rng.Cells.CountLarge = 1 Then
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = rng.Value
    Else
        v = rng.Value
    End If
    nf = UBound(v, 1): nc = UBound(v, 2)
    ReDim filas(1 To nf)
    ReDim celdas(1 To nc)
    For r = 1 To nf
        For c = 1 To nc
            celdas(c) = J(v(r, c))
        Next c
        filas(r) = "[" & RecortarNulos(Join(celdas, ",")) & "]"
    Next r
    ExportarHoja = "{""nombre"":" & Q(ws.Name) & _
                   ",""visible"":" & IIf(ws.Visible = -1, "true", "false") & _
                   ",""fila"":" & rng.Row & ",""columna"":" & rng.Column & _
                   ",""valores"":[" & Join(filas, ",") & "]}"
End Function

' quita los null del final de una fila para que el archivo sea más pequeño
Private Function RecortarNulos(ByVal s As String) As String
    Do While Right$(s, 5) = ",null"
        s = Left$(s, Len(s) - 5)
    Loop
    If s = "null" Then s = ""
    RecortarNulos = s
End Function

Private Function J(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbEmpty, vbNull
            J = "null"
        Case vbBoolean
            J = IIf(v, "true", "false")
        Case vbDate
            J = """" & Year(v) & "-" & Format$(Month(v), "00") & "-" & Format$(Day(v), "00") & "T" & _
                Format$(Hour(v), "00") & ":" & Format$(Minute(v), "00") & ":" & Format$(Second(v), "00") & """"
        Case vbError
            J = """#ERROR"""
        Case vbString
            If Len(v) = 0 Then J = "null" Else J = Q(CStr(v))
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte, 20
            J = Numero(CDbl(v))
        Case Else
            J = Q(CStr(v))
    End Select
End Function

' número con punto decimal, sin depender de la configuración regional
Private Function Numero(ByVal d As Double) As String
    Dim s As String
    s = Trim$(Str$(d))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    Numero = s
End Function

' texto JSON entre comillas; todo lo que no es ASCII va como \uXXXX
Private Function Q(ByVal s As String) As String
    Dim i As Long, code As Long, out() As String, ch As String
    If Len(s) = 0 Then Q = """""": Exit Function
    ReDim out(1 To Len(s))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        Select Case code
            Case 34: out(i) = "\"""
            Case 92: out(i) = "\\"
            Case 10: out(i) = "\n"
            Case 13: out(i) = "\r"
            Case 9: out(i) = "\t"
            Case 32 To 126: out(i) = ch
            Case Else: out(i) = "\u" & Right$("000" & LCase$(Hex$(code)), 4)
        End Select
    Next i
    Q = """" & Join(out, "") & """"
End Function

'=========================================================================================
'  GITHUB: subir (crear o actualizar) un archivo con la API de contenidos
'  Devuelve el código HTTP; 0 si el archivo ya tenía exactamente ese contenido.
'=========================================================================================
Private Function SubirArchivo(ByVal ruta As String, ByVal contenido As String, ByVal mensaje As String, _
                              ByVal tk As String, ByRef resp As String) As Long
    Dim url As String, http As Object, sha As String, b64 As String, actual As String, cuerpo As String
    url = "https://api.github.com/repos/" & GITHUB_USUARIO & "/" & GITHUB_REPO & "/contents/" & ruta
    b64 = Base64(contenido)

    ' 1) ¿existe ya? (se necesita su "sha" para reemplazarlo)
    Set http = NuevoHttp()
    On Error GoTo SinRed
    http.Open "GET", url & "?ref=" & GITHUB_RAMA & "&t=" & Format$(Timer * 1000, "0"), False
    Encabezados http, tk
    http.send
    On Error GoTo 0
    Select Case http.Status
        Case 200
            sha = Campo(CStr(http.responseText), "sha")
            actual = Replace(Replace(Campo(CStr(http.responseText), "content"), "\n", ""), vbLf, "")
            If actual = b64 Then SubirArchivo = 0: Exit Function
        Case 404
            ' archivo nuevo, salvo que el 404 sea del repositorio: se verá en el PUT
        Case Else
            resp = http.responseText: SubirArchivo = http.Status: Exit Function
    End Select

    ' 2) crear o reemplazar
    cuerpo = "{""message"":" & Q(mensaje) & ",""content"":""" & b64 & """,""branch"":""" & GITHUB_RAMA & """" & _
             IIf(Len(sha) > 0, ",""sha"":""" & sha & """", "") & "}"
    Set http = NuevoHttp()
    On Error GoTo SinRed
    http.Open "PUT", url, False
    Encabezados http, tk
    http.setRequestHeader "Content-Type", "application/json"
    http.send cuerpo
    On Error GoTo 0
    resp = http.responseText
    SubirArchivo = http.Status
    Exit Function
SinRed:
    resp = Err.Description
    SubirArchivo = -1
End Function

Private Function NuevoHttp() As Object
    On Error Resume Next
    Set NuevoHttp = CreateObject("MSXML2.XMLHTTP.6.0")          ' usa el proxy de Windows
    If NuevoHttp Is Nothing Then Set NuevoHttp = CreateObject("MSXML2.ServerXMLHTTP.6.0")
End Function

Private Sub Encabezados(ByVal http As Object, ByVal tk As String)
    http.setRequestHeader "Authorization", "Bearer " & tk
    http.setRequestHeader "Accept", "application/vnd.github+json"
    http.setRequestHeader "X-GitHub-Api-Version", "2022-11-28"
    http.setRequestHeader "User-Agent", "golty-informe-excel"
    http.setRequestHeader "Cache-Control", "no-cache"
End Sub

' lee el valor de texto de un campo de primer nivel en una respuesta JSON simple
Private Function Campo(ByVal json As String, ByVal nombre As String) As String
    Dim p As Long, q2 As Long
    p = InStr(1, json, """" & nombre & """:")
    If p = 0 Then Exit Function
    p = InStr(p + Len(nombre) + 3, json, """")
    If p = 0 Then Exit Function
    q2 = InStr(p + 1, json, """")
    If q2 = 0 Then Exit Function
    Campo = Mid$(json, p + 1, q2 - p - 1)
End Function

Private Function Base64(ByVal texto As String) As String
    Dim bytes() As Byte, doc As Object, nodo As Object
    bytes = StrConv(texto, vbFromUnicode)          ' el texto es ASCII puro (ver función Q)
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set nodo = doc.createElement("b64")
    nodo.DataType = "bin.base64"
    nodo.nodeTypedValue = bytes
    Base64 = Replace(Replace(nodo.Text, vbLf, ""), vbCr, "")
End Function
