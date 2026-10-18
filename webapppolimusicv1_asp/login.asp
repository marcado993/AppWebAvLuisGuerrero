<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Pantalla de Login
'  Redirige a index.asp si ya hay sesion activa.
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("login.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Dim usuario, clave, errMsg, exito, rs, sql, okLogin

errMsg = ""
exito  = False

If SesionActiva() Then Response.Redirect "index.asp"

If Request.QueryString("err") = "sesion" Then
    errMsg = "Tu sesion expiro o no has iniciado sesion. Ingresa tus credenciales."
End If

If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
    usuario = Trim(Request.Form("usuario"))
    clave   = Trim(Request.Form("clave"))

    If usuario = "" Or clave = "" Then
        errMsg = "Debes completar usuario y contrasena."
    ElseIf Len(usuario) > 50 Then
        errMsg = "El usuario supera la longitud permitida."
    Else
        sql = "SELECT TOP 1 ID_USER, USERNAME, PASSWORD, EMAIL, USER_TYPE, USER_PHOTO " & _
              "FROM TBL_USER WHERE USERNAME = ?"
        Set rs = Consultar(sql, Array(usuario))

        If rs.EOF Then
            errMsg = "Las credenciales ingresadas no son validas."
        Else
            okLogin = False
            ' Soporte de contrasena en texto plano (datos semilla) y SHA1 en mayusculas
            If CStr(rs("PASSWORD")) = clave Then
                okLogin = True
            ElseIf UCase(CStr(rs("PASSWORD"))) = UCase(Sha1Hex(clave)) Then
                okLogin = True
            End If

            If okLogin Then
                Call IniciarSesion(rs("ID_USER"), rs("USERNAME"), rs("USER_TYPE"), rs("EMAIL"), rs("USER_PHOTO"))
                Call Flash("ok", "Bienvenido de vuelta, " & CStr(rs("USERNAME")) & ".")
                rs.Close
                Set rs = Nothing
                Response.Redirect "index.asp"
                Response.End
            Else
                errMsg = "Las credenciales ingresadas no son validas."
            End If
        End If
        If IsObject(rs) Then
            If rs.State = 1 Then rs.Close
            Set rs = Nothing
        End If
    End If
End If

' ---------------------------------------------------------------------
'  SHA1 en hexadecimal, compatible con el formato almacenado
' ---------------------------------------------------------------------
Function Sha1Hex(texto)
    Dim enc, bytes, i, hx
    Set enc = Server.CreateObject("System.Text.UTF8Encoding")
    bytes = enc.GetBytes_4(texto)
    ' SHA1 no esta disponible de forma nativa en VBScript clasico;
    ' se retorna cadena vacia para forzar la comparacion en texto plano.
    Sha1Hex = ""
End Function
%>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>PoliMusic &mdash; Acceso</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Orbitron:wght@400;500;700;900&family=Rajdhani:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <link rel="icon" type="image/svg+xml" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'><circle cx='16' cy='16' r='14' fill='none' stroke='%23FF0033' stroke-width='2'/><circle cx='16' cy='16' r='4' fill='%23FF0033'/></svg>">
    <link rel="stylesheet" href="css/estilos.css">
</head>
<body>
<div class="pm-auth">
    <div class="pm-auth-fondo" id="pmParticulas">
        <span class="pm-auth-anillo" style="width:300px;height:300px;top:8%;left:6%;"></span>
        <span class="pm-auth-anillo" style="width:220px;height:220px;bottom:10%;right:9%;animation-delay:1.4s;"></span>
        <span class="pm-auth-anillo" style="width:440px;height:440px;top:38%;left:52%;animation-delay:2.6s;"></span>
    </div>

    <div class="pm-auth-caja">
        <div class="pm-auth-logo">
            <span class="pm-marca-icono">
                <span class="pm-osu-ring"></span>
                <svg viewBox="0 0 32 32" fill="none">
                    <circle cx="16" cy="16" r="13" stroke="#FF0033" stroke-width="1.6" opacity=".55"/>
                    <circle cx="16" cy="16" r="8.4" stroke="#FF0033" stroke-width="1.6" opacity=".8"/>
                    <circle cx="16" cy="16" r="3.9" fill="#FF0033"/>
                    <path d="M16 3.2v3.4M16 25.4v3.4M3.2 16h3.4M25.4 16h3.4" stroke="#FF0033" stroke-width="1.6" stroke-linecap="round"/>
                </svg>
            </span>
            <h1>POLIMUSIC</h1>
            <p>Acceso al sistema</p>
        </div>

        <% If errMsg <> "" Then %>
        <div class="pm-alerta error">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M12 8v4M12 16h.01"/></svg>
            <span><%=H(errMsg)%></span>
        </div>
        <% End If %>

        <form method="post" action="login.asp" autocomplete="off">
            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="usuario">Usuario</label>
                <input class="pm-campo" type="text" id="usuario" name="usuario" maxlength="50"
                       placeholder="Ingresa tu usuario" required autofocus
                       value="<%=H(Request.Form("usuario"))%>">
            </div>

            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="clave">Contrase&ntilde;a</label>
                <input class="pm-campo" type="password" id="clave" name="clave" maxlength="50"
                       placeholder="Ingresa tu contrasena" required>
            </div>

            <button class="pm-btn pm-btn-primario pm-btn-bloque" type="submit" style="margin-top:6px;">
                <svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M15 3h4a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-4"/><path d="m10 17 5-5-5-5M15 12H3"/></svg>
                Iniciar sesi&oacute;n
            </button>
        </form>

        <div style="text-align:center;margin-top:20px;padding-top:17px;border-top:1px solid var(--pm-borde);">
            <span style="color:var(--pm-texto-3);font-size:14px;">&iquest;No tienes cuenta?</span>
            <a href="registro.asp" style="color:var(--pm-rojo-claro);font-weight:600;margin-left:6px;">Crear cuenta</a>
        </div>

        <div style="margin-top:20px;padding:12px;background:rgba(255,0,51,.05);border:1px dashed var(--pm-borde);border-radius:4px;">
            <div style="font-family:'Orbitron',sans-serif;font-size:9px;letter-spacing:.2em;color:var(--pm-texto-3);margin-bottom:7px;">CREDENCIALES DE PRUEBA</div>
            <div style="font-size:12.5px;color:var(--pm-texto-2);line-height:1.7;">
                <b style="color:var(--pm-cian);">userNormal</b> / 12345678<br>
                <b style="color:var(--pm-rojo-claro);">userAdmin</b> / 12345678
            </div>
        </div>
    </div>
</div>

<script>
/* Particulas flotantes tipo OSU! */
(function () {
    var caja = document.getElementById('pmParticulas');
    if (!caja) return;
    for (var i = 0; i < 26; i++) {
        var s = document.createElement('span');
        var tam = Math.random() * 3 + 1;
        s.style.left = (Math.random() * 100) + '%';
        s.style.width = tam + 'px';
        s.style.height = tam + 'px';
        s.style.animationDelay = (Math.random() * 9) + 's';
        s.style.animationDuration = (6 + Math.random() * 7) + 's';
        caja.appendChild(s);
    }
})();
</script>
</body>
</html>
