<%
' =====================================================================
'  POLIMUSIC - Funciones utilitarias
'  Archivo: includes/utilidades.asp
' =====================================================================

' ---------------------------------------------------------------------
'  Ternario: devuelve el valor correspondiente segun la condicion.
'  Uso: If3(condicion, valorSi, valorNo)
' ---------------------------------------------------------------------
Function If3(condicion, valorSi, valorNo)
    If condicion Then
        If3 = valorSi
    Else
        If3 = valorNo
    End If
End Function

' ---------------------------------------------------------------------
'  Codifica texto para salida HTML segura (anti XSS).
' ---------------------------------------------------------------------
Function H(valor)
    Dim s
    If IsNull(valor) Or IsEmpty(valor) Then
        H = ""
        Exit Function
    End If
    s = CStr(valor)
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, "'", "&#39;")
    H = s
End Function

' ---------------------------------------------------------------------
'  Codifica texto para incrustar dentro de una cadena JavaScript.
' ---------------------------------------------------------------------
Function Js(valor)
    Dim s
    If IsNull(valor) Or IsEmpty(valor) Then
        Js = ""
        Exit Function
    End If
    s = CStr(valor)
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, "'", "\'")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    Js = s
End Function

' ---------------------------------------------------------------------
'  Convierte las rutas relativas almacenadas en la BD
'  ("~/SongFilesAndImages_resources/...") en rutas web utilizables.
' ---------------------------------------------------------------------
Function RutaRecurso(rutaBD, rutaPorDefecto)
    Dim s
    ' VBScript evalua ambos lados del Or, por lo que IsNull debe
    ' comprobarse primero y salir antes de tocar CStr sobre un Null.
    If IsNull(rutaBD) Or IsEmpty(rutaBD) Then
        RutaRecurso = rutaPorDefecto
        Exit Function
    End If
    s = Trim(CStr(rutaBD))
    If s = "" Then
        RutaRecurso = rutaPorDefecto
        Exit Function
    End If
    s = Replace(s, "\", "/")
    If Left(s, 2) = "~/" Then
        s = Mid(s, 3)
    ElseIf Left(s, 1) = "~" Then
        s = Mid(s, 2)
    End If
    If Left(s, 1) = "/" Then s = Mid(s, 2)
    RutaRecurso = s
End Function

' ---------------------------------------------------------------------
'  Devuelve la imagen del album con respaldo generativo (initiales).
' ---------------------------------------------------------------------
Function ImagenAlbum(rs, idx)
    If Not rs.EOF Then
        ImagenAlbum = RutaRecurso(rs.Fields("ALBUM_IMAGE_PATH").Value, "SongFilesAndImages_resources/PlaylistImages/default.jpg")
    Else
        ImagenAlbum = "SongFilesAndImages_resources/PlaylistImages/default.jpg"
    End If
End Function

' ---------------------------------------------------------------------
'  Formatea un numero entero con separador de miles.
' ---------------------------------------------------------------------
Function Numero(n)
    Dim s, i, out, c
    If IsNull(n) Then
        Numero = "0"
        Exit Function
    End If
    s = CStr(CLng(n))
    out = ""
    For i = Len(s) To 1 Step -1
        c = Mid(s, i, 1)
        out = c & out
        If (Len(s) - i + 1) Mod 3 = 0 And i > 1 Then out = "," & out
    Next
    If Left(s, 1) = "-" And Left(out, 1) = "," Then out = Mid(out, 2)
    Numero = out
End Function

' ---------------------------------------------------------------------
'  Formatea fecha a formato dd/mm/aaaa.
' ---------------------------------------------------------------------
Function FechaCorta(f)
    If IsNull(f) Or IsEmpty(f) Then
        FechaCorta = "&mdash;"
        Exit Function
    End If
    On Error Resume Next
    FechaCorta = Right("0" & Day(f), 2) & "/" & Right("0" & Month(f), 2) & "/" & Year(f)
    If Err.Number <> 0 Then
        FechaCorta = "&mdash;"
        Err.Clear
    End If
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------
'  Devuelve el texto del catalogo para un COD dentro de un padre.
' ---------------------------------------------------------------------
Function ValorCatalogo(codPadre, codHijo)
    Dim v
    v = Escalar("SELECT TOP 1 [VALUE] FROM TBL_CATALOG WHERE COD_CATALOG_PARENT = ? AND COD_CATALOG = ?", Array(CStr(codPadre), CStr(codHijo)))
    If IsNull(v) Then
        ValorCatalogo = "&mdash;"
    Else
        ValorCatalogo = CStr(v)
    End If
End Function

' ---------------------------------------------------------------------
'  Genera iniciales a partir de un nombre para avatares de respaldo.
' ---------------------------------------------------------------------
Function Iniciales(texto)
    Dim partes, i, r, t
    If IsNull(texto) Or IsEmpty(texto) Then
        Iniciales = "??"
        Exit Function
    End If
    t = Trim(CStr(texto))
    If t = "" Then
        Iniciales = "??"
        Exit Function
    End If
    partes = Split(t, " ")
    r = ""
    For i = 0 To UBound(partes)
        If Len(Trim(partes(i))) > 0 And Len(r) < 2 Then
            r = r & UCase(Left(Trim(partes(i)), 1))
        End If
    Next
    If Len(r) = 0 Then r = "??"
    Iniciales = r
End Function

' ---------------------------------------------------------------------
'  Trunca texto a una longitud maxima.
' ---------------------------------------------------------------------
Function Truncar(texto, maximo)
    Dim s
    If IsNull(texto) Or IsEmpty(texto) Then
        Truncar = ""
        Exit Function
    End If
    s = CStr(texto)
    If Len(s) <= maximo Then
        Truncar = s
    Else
        Truncar = Left(s, maximo - 1) & Chr(133)
    End If
End Function
%>
