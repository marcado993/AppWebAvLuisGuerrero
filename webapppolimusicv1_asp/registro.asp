<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Registro / Enrolamiento de usuario
'  Crea usuarios con USER_TYPE = 0 (Usuario Normal).
'  El tipo se resuelve desde TBL_CATALOG (USER TYPE).
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("registro.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Dim usuario, correo, clave, clave2, fechaNac, errMsg, okRegistro
Dim rs, sql, existeUser, existeMail, idTipoUsuario, edad

usuario = "" : correo = "" : fechaNac = ""
errMsg = ""
okRegistro = False

If SesionActiva() Then Response.Redirect "index.asp"

' ID del tipo de usuario normal tomado del catalogo "USER TYPE"
idTipoUsuario = 0
If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
    usuario   = Trim(Request.Form("usuario"))
    correo    = Trim(Request.Form("correo"))
    clave     = Trim(Request.Form("clave"))
    clave2    = Trim(Request.Form("clave2"))
    fechaNac  = Trim(Request.Form("nacimiento"))

    ' --------------------------- Validaciones ---------------------------
    If usuario = "" Or correo = "" Or clave = "" Or clave2 = "" Then
        errMsg = "Todos los campos obligatorios deben completarse."
    ElseIf Len(usuario) < 4 Or Len(usuario) > 50 Then
        errMsg = "El usuario debe tener entre 4 y 50 caracteres."
    ElseIf InStr(1, usuario, " ", 1) > 0 Then
        errMsg = "El usuario no puede contener espacios."
    ElseIf Len(correo) > 50 Or InStr(correo, "@") = 0 Or InStr(correo, ".") = 0 Then
        errMsg = "Ingresa un correo electronico valido."
    ElseIf Len(clave) < 8 Then
        errMsg = "La contrasena debe tener al menos 8 caracteres."
    ElseIf Not TieneRequisitos(clave) Then
        errMsg = "La contrasena debe incluir al menos una letra y un numero."
    ElseIf clave <> clave2 Then
        errMsg = "Las contrasenas no coinciden."
    ElseIf fechaNac = "" Then
        errMsg = "Debes indicar tu fecha de nacimiento."
    Else
        On Error Resume Next
        edad = DateDiff("yyyy", CDate(fechaNac), Date())
        If Err.Number <> 0 Then
            errMsg = "El formato de fecha de nacimiento no es valido."
            Err.Clear
        End If
        On Error GoTo 0

        If errMsg = "" Then
            If edad < 13 Then
                errMsg = "Debes tener al menos 13 anos para registrarte."
            ElseIf edad > 110 Then
                errMsg = "La fecha de nacimiento ingresada no es valida."
            End If
        End If
    End If

    ' --------------------------- Unicidad -------------------------------
    If errMsg = "" Then
        existeUser = Escalar("SELECT COUNT(*) FROM TBL_USER WHERE USERNAME = ?", Array(usuario))
        If CLng(existeUser) > 0 Then errMsg = "Ese nombre de usuario ya esta en uso."

        existeMail = Escalar("SELECT COUNT(*) FROM TBL_USER WHERE EMAIL = ?", Array(correo))
        If CLng(existeMail) > 0 And errMsg = "" Then errMsg = "Ese correo ya tiene una cuenta registrada."
    End If

    ' --------------------------- Insercion ------------------------------
    If errMsg = "" Then
        ' Tipo de usuario desde el catalogo; si no existe, se usa 0
        Dim vTipo
        vTipo = Escalar("SELECT TOP 1 COD_CATALOG FROM TBL_CATALOG WHERE COD_CATALOG_PARENT = '1' AND UPPER([VALUE]) = 'USER'", Null)
        If Not IsNull(vTipo) Then idTipoUsuario = CLng(vTipo)
        If idTipoUsuario < 0 Or idTipoUsuario > 1 Then idTipoUsuario = ROL_USUARIO

        sql = "INSERT INTO TBL_USER (USERNAME, PASSWORD, EMAIL, BIRTHDAY, USER_TYPE) VALUES (?, ?, ?, ?, ?)"
        On Error Resume Next
        Call Ejecutar(sql, Array(usuario, clave, correo, CDate(fechaNac), idTipoUsuario))
        If Err.Number <> 0 Then
            errMsg = "No fue posible completar el registro. Intenta nuevamente."
            Err.Clear
        Else
            okRegistro = True
        End If
        On Error GoTo 0
    End If
End If

' ---------------------------------------------------------------------
'  Reglas minimas de complejidad de contrasena
' ---------------------------------------------------------------------
Function TieneRequisitos(p)
    Dim i, c, hayLetra, hayNumero
    hayLetra = False : hayNumero = False
    For i = 1 To Len(p)
        c = Mid(p, i, 1)
        If (c >= "0" And c <= "9") Then hayNumero = True
        If (UCase(c) >= "A" And UCase(c) <= "Z") Then hayLetra = True
    Next
    TieneRequisitos = (hayLetra And hayNumero)
End Function
%>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>PoliMusic &mdash; Registro</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Orbitron:wght@400;500;700;900&family=Rajdhani:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <link rel="icon" type="image/svg+xml" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'><circle cx='16' cy='16' r='14' fill='none' stroke='%23FF0033' stroke-width='2'/><circle cx='16' cy='16' r='4' fill='%23FF0033'/></svg>">
    <link rel="stylesheet" href="css/estilos.css">
</head>
<body>
<div class="pm-auth">
    <div class="pm-auth-fondo" id="pmParticulas">
        <span class="pm-auth-anillo" style="width:320px;height:320px;top:6%;right:7%;"></span>
        <span class="pm-auth-anillo" style="width:230px;height:230px;bottom:8%;left:8%;animation-delay:1.6s;"></span>
    </div>

    <div class="pm-auth-caja" style="max-width:508px;">
        <div class="pm-auth-logo">
            <span class="pm-marca-icono">
                <span class="pm-osu-ring"></span>
                <svg viewBox="0 0 32 32" fill="none">
                    <circle cx="16" cy="16" r="13" stroke="#FF0033" stroke-width="1.6" opacity=".55"/>
                    <circle cx="16" cy="16" r="8.4" stroke="#FF0033" stroke-width="1.6" opacity=".8"/>
                    <circle cx="16" cy="16" r="3.9" fill="#FF0033"/>
                </svg>
            </span>
            <h1>REGISTRO</h1>
            <p>Enrolamiento de usuario</p>
        </div>

        <% If okRegistro Then %>
        <div class="pm-alerta ok">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M20 6 9 17l-5-5"/></svg>
            <span><b>Registro exitoso.</b> Tu cuenta fue creada como <b>Usuario Normal</b>. Ya puedes iniciar sesi&oacute;n.</span>
        </div>
        <a class="pm-btn pm-btn-primario pm-btn-bloque" href="login.asp">Ir al inicio de sesi&oacute;n</a>
        <% Else %>

        <% If errMsg <> "" Then %>
        <div class="pm-alerta error">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M12 8v4M12 16h.01"/></svg>
            <span><%=H(errMsg)%></span>
        </div>
        <% End If %>

        <form method="post" action="registro.asp" id="pmFormRegistro" autocomplete="off">
            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="usuario">Nombre de usuario</label>
                <input class="pm-campo" type="text" id="usuario" name="usuario" maxlength="50" required
                       placeholder="Minimo 4 caracteres, sin espacios"
                       value="<%=H(Request.Form("usuario"))%>">
                <div class="pm-ayuda" id="ayudaUsuario">Este nombre te identificara dentro de PoliMusic.</div>
            </div>

            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="correo">Correo electronico</label>
                <input class="pm-campo" type="email" id="correo" name="correo" maxlength="50" required
                       placeholder="usuario@epn.edu.ec"
                       value="<%=H(Request.Form("correo"))%>">
                <div class="pm-ayuda" id="ayudaCorreo">Se usa para identificar tu cuenta.</div>
            </div>

            <div class="pm-fila-campos">
                <div class="pm-grupo">
                    <label class="pm-etiqueta-campo" for="clave">Contrase&ntilde;a</label>
                    <input class="pm-campo" type="password" id="clave" name="clave" maxlength="50" required
                           placeholder="Minimo 8 caracteres">
                    <div class="pm-fuerza"><i id="f1"></i><i id="f2"></i><i id="f3"></i></div>
                </div>
                <div class="pm-grupo">
                    <label class="pm-etiqueta-campo" for="clave2">Repetir contrase&ntilde;a</label>
                    <input class="pm-campo" type="password" id="clave2" name="clave2" maxlength="50" required
                           placeholder="Confirma la contrasena">
                    <div class="pm-ayuda" id="ayudaClave2">&nbsp;</div>
                </div>
            </div>

            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="nacimiento">Fecha de nacimiento</label>
                <input class="pm-campo" type="date" id="nacimiento" name="nacimiento" required
                       value="<%=H(Request.Form("nacimiento"))%>">
                <div class="pm-ayuda" id="ayudaFecha">Debes tener al menos 13 a&ntilde;os.</div>
            </div>

            <div class="pm-grupo" style="display:flex;align-items:flex-start;gap:9px;">
                <input type="checkbox" id="terminos" required style="margin-top:5px;accent-color:var(--pm-rojo);">
                <label for="terminos" style="font-size:13px;color:var(--pm-texto-2);cursor:pointer;">
                    Acepto que mis datos sean almacenados en la base de datos <b>BDD_PoliMusic</b> con fines academicos.
                </label>
            </div>

            <button class="pm-btn pm-btn-primario pm-btn-bloque" type="submit" id="pmBtnRegistrar" style="margin-top:6px;">
                <svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M19 8v6M22 11h-6"/></svg>
                Crear mi cuenta
            </button>
        </form>

        <div style="text-align:center;margin-top:20px;padding-top:17px;border-top:1px solid var(--pm-borde);">
            <span style="color:var(--pm-texto-3);font-size:14px;">&iquest;Ya tienes una cuenta?</span>
            <a href="login.asp" style="color:var(--pm-rojo-claro);font-weight:600;margin-left:6px;">Iniciar sesi&oacute;n</a>
        </div>
        <% End If %>
    </div>
</div>

<script>
(function () {
    /* Particulas */
    var caja = document.getElementById('pmParticulas');
    if (caja) {
        for (var i = 0; i < 24; i++) {
            var s = document.createElement('span');
            var tam = Math.random() * 3 + 1;
            s.style.left = (Math.random() * 100) + '%';
            s.style.width = tam + 'px'; s.style.height = tam + 'px';
            s.style.animationDelay = (Math.random() * 9) + 's';
            s.style.animationDuration = (6 + Math.random() * 7) + 's';
            caja.appendChild(s);
        }
    }

    var fUser = document.getElementById('usuario');
    var fMail = document.getElementById('correo');
    var fCla  = document.getElementById('clave');
    var fCla2 = document.getElementById('clave2');
    var fNac  = document.getElementById('nacimiento');
    var aUser = document.getElementById('ayudaUsuario');
    var aMail = document.getElementById('ayudaCorreo');
    var aCla2 = document.getElementById('ayudaClave2');
    var aNac  = document.getElementById('ayudaFecha');
    var btn   = document.getElementById('pmBtnRegistrar');

    function clase(campo, estado) {
        campo.classList.remove('error', 'ok');
        if (estado) campo.classList.add(estado);
    }
    function ayuda(el, txt, estado) {
        el.className = 'pm-ayuda' + (estado ? ' ' + estado : '');
        el.innerHTML = txt || '&nbsp;';
    }

    /* Fuerza de contrasena */
    function fuerza() {
        var v = fCla.value, p = 0;
        if (v.length >= 8) p++;
        if (/[A-Z]/.test(v) && /[a-z]/.test(v)) p++;
        if (/[0-9]/.test(v) && /[^A-Za-z0-9]/.test(v)) p++;
        if (v.length >= 12) p = Math.min(3, p + 1);
        ['f1','f2','f3'].forEach(function (id, i) {
            var el = document.getElementById(id);
            el.className = i < p ? ('on-' + p) : '';
        });
        return p;
    }

    function validarUsuario() {
        var v = fUser.value.trim();
        if (v.length === 0) { clase(fUser, null); ayuda(aUser, 'Este nombre te identificara dentro de PoliMusic.'); return false; }
        if (/\s/.test(v)) { clase(fUser, 'error'); ayuda(aUser, 'No se permiten espacios en el usuario.', 'error'); return false; }
        if (v.length < 4) { clase(fUser, 'error'); ayuda(aUser, 'Minimo 4 caracteres.', 'error'); return false; }
        clase(fUser, 'ok'); ayuda(aUser, 'Disponible para usar.', 'ok'); return true;
    }

    function validarCorreo() {
        var v = fMail.value.trim();
        if (v.length === 0) { clase(fMail, null); ayuda(aMail, 'Se usa para identificar tu cuenta.'); return false; }
        if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v)) { clase(fMail, 'error'); ayuda(aMail, 'Formato de correo no valido.', 'error'); return false; }
        clase(fMail, 'ok'); ayuda(aMail, 'Formato correcto.', 'ok'); return true;
    }

    function validarClave2() {
        if (fCla2.value.length === 0) { clase(fCla2, null); ayuda(aCla2, ''); return false; }
        if (fCla.value !== fCla2.value) { clase(fCla2, 'error'); ayuda(aCla2, 'Las contrasenas no coinciden.', 'error'); return false; }
        clase(fCla2, 'ok'); ayuda(aCla2, 'Las contrasenas coinciden.', 'ok'); return true;
    }

    function validarNacimiento() {
        if (!fNac.value) { clase(fNac, null); ayuda(aNac, 'Debes tener al menos 13 a\u00f1os.'); return false; }
        var hoy = new Date(), f = new Date(fNac.value);
        var edad = hoy.getFullYear() - f.getFullYear();
        var m = hoy.getMonth() - f.getMonth();
        if (m < 0 || (m === 0 && hoy.getDate() < f.getDate())) edad--;
        if (edad < 13) { clase(fNac, 'error'); ayuda(aNac, 'Debes tener al menos 13 a\u00f1os.', 'error'); return false; }
        if (edad > 110) { clase(fNac, 'error'); ayuda(aNac, 'Fecha no valida.', 'error'); return false; }
        clase(fNac, 'ok'); ayuda(aNac, 'Edad valida: ' + edad + ' a\u00f1os.', 'ok'); return true;
    }

    [fUser, fMail, fCla, fCla2, fNac].forEach(function (f) {
        if (f) f.addEventListener('input', function () { fuerza(); });
        if (f) f.addEventListener('blur', function () {
            if (f === fUser) validarUsuario();
            if (f === fMail) validarCorreo();
            if (f === fCla) { fuerza(); validarClave2(); }
            if (f === fCla2) validarClave2();
            if (f === fNac) validarNacimiento();
        });
    });

    var form = document.getElementById('pmFormRegistro');
    if (form) {
        form.addEventListener('submit', function (e) {
            var ok = validarUsuario() & validarCorreo() & validarClave2() & validarNacimiento();
            if (!ok) { e.preventDefault(); btn.innerHTML = 'Revisa los campos marcados'; setTimeout(function(){ btn.innerHTML = 'Crear mi cuenta'; }, 2200); }
        });
    }
})();
</script>
</body>
</html>
