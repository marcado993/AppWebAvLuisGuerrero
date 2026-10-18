<%
' =====================================================================
'  POLIMUSIC - Seguridad, sesion y control de roles
'  Archivo: includes/seguridad.asp
'  Roles:  USER_TYPE 0 = Usuario Normal | 1 = Administrador
' =====================================================================

Const ROL_USUARIO = 0
Const ROL_ADMIN   = 1

Const APP_NOMBRE = "POLIMUSIC"

' ---------------------------------------------------------------------
'  Guardia: exige sesion activa. Redirige al login si no existe.
' ---------------------------------------------------------------------
Sub ExigirSesion()
    If Session("PM_ID_USER") = "" Or IsEmpty(Session("PM_ID_USER")) Then
        Response.Redirect "login.asp?err=sesion"
    End If
End Sub

' ---------------------------------------------------------------------
'  Guardia: exige rol administrador.
' ---------------------------------------------------------------------
Sub ExigirAdmin()
    Call ExigirSesion()
    If CInt(Session("PM_USER_TYPE")) <> ROL_ADMIN Then
        Response.Redirect "index.asp?err=permiso"
    End If
End Sub

' ---------------------------------------------------------------------
'  Indica si hay sesion activa.
' ---------------------------------------------------------------------
Function SesionActiva()
    SesionActiva = (Not IsEmpty(Session("PM_ID_USER")) And Session("PM_ID_USER") <> "")
End Function

' ---------------------------------------------------------------------
'  Indica si el usuario en sesion es administrador.
' ---------------------------------------------------------------------
Function EsAdmin()
    If Not SesionActiva() Then
        EsAdmin = False
    Else
        EsAdmin = (CInt(Session("PM_USER_TYPE")) = ROL_ADMIN)
    End If
End Function

' ---------------------------------------------------------------------
'  Nombre visible del usuario en sesion.
' ---------------------------------------------------------------------
Function UsuarioSesion()
    If SesionActiva() Then
        UsuarioSesion = CStr(Session("PM_USERNAME"))
    Else
        UsuarioSesion = "Invitado"
    End If
End Function

' ---------------------------------------------------------------------
'  Nombre del rol en sesion.
' ---------------------------------------------------------------------
Function RolSesion()
    If Not SesionActiva() Then
        RolSesion = "Invitado"
    ElseIf EsAdmin() Then
        RolSesion = "Administrador"
    Else
        RolSesion = "Usuario"
    End If
End Function

' ---------------------------------------------------------------------
'  Token anti CSRF simple almacenado en sesion.
' ---------------------------------------------------------------------
Function TokenCsrf()
    If Session("PM_CSRF") = "" Or IsEmpty(Session("PM_CSRF")) Then
        Randomize
        Session("PM_CSRF") = Replace(CStr(Year(Now) & Month(Now) & Day(Now) & Hour(Now) & Minute(Now) & Second(Now) & Int(Rnd() * 900000 + 100000)), " ", "")
    End If
    TokenCsrf = CStr(Session("PM_CSRF"))
End Function

' ---------------------------------------------------------------------
'  Valida el token anti CSRF recibido por POST.
' ---------------------------------------------------------------------
Function CsrfValido()
    CsrfValido = (CStr(Request.Form("csrf")) <> "" And CStr(Request.Form("csrf")) = CStr(Session("PM_CSRF")))
End Function

' ---------------------------------------------------------------------
'  Crea la sesion del usuario a partir de su ID.
' ---------------------------------------------------------------------
Function IniciarSesion(idUsuario, nombreUsuario, tipoUsuario, correo, foto)
    Session("PM_ID_USER")   = CLng(idUsuario)
    Session("PM_USERNAME")  = CStr(nombreUsuario)
    Session("PM_USER_TYPE") = CInt(tipoUsuario)
    Session("PM_EMAIL")     = CStr(correo)
    Session("PM_PHOTO")     = CStr(foto)
    Session.Timeout         = 45
End Function

' ---------------------------------------------------------------------
'  Destruye por completo la sesion.
' ---------------------------------------------------------------------
Sub CerrarSesion()
    Session.Contents.RemoveAll()
    Session.Abandon()
End Sub

' ---------------------------------------------------------------------
'  Mensaje flash temporal (se muestra una vez).
' ---------------------------------------------------------------------
Sub Flash(tipo, mensaje)
    Session("PM_FLASH_TIPO") = tipo
    Session("PM_FLASH_MSG")  = mensaje
End Sub

Function FlashHay()
    FlashHay = (Not IsEmpty(Session("PM_FLASH_MSG")) And CStr(Session("PM_FLASH_MSG")) <> "")
End Function

Function FlashTipo()
    FlashTipo = CStr(Session("PM_FLASH_TIPO"))
End Function

Function FlashMsg()
    FlashMsg = CStr(Session("PM_FLASH_MSG"))
End Function

Sub FlashLimpiar()
    Session("PM_FLASH_MSG")  = ""
    Session("PM_FLASH_TIPO") = ""
End Sub
%>
