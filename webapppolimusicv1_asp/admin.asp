<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Panel de Administracion (solo rol ADMIN)
'  Gestiona usuarios (cambio de rol, alta y baja) y resumen del sistema.
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("admin.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
' Exige rol administrador (redirige si no lo es)
Call ExigirAdmin()

Dim PAGINA_ACTIVA, rs, accion, idObjetivo, idUser
PAGINA_ACTIVA = "admin"
idUser = CLng(Session("PM_ID_USER"))
accion = LCase(Trim(Request.QueryString("accion")))
idObjetivo = Request.QueryString("id")

' --------------------- Cambio de rol ---------------------
If accion = "rol" And IsNumeric(idObjetivo) And Request.ServerVariables("REQUEST_METHOD") = "GET" Then
    Dim nuevoRol
    nuevoRol = Trim(Request.QueryString("valor"))
    If CLng(idObjetivo) = idUser Then
        Call Flash("error", "No puedes modificar tu propio rol.")
    ElseIf nuevoRol <> "0" And nuevoRol <> "1" Then
        Call Flash("error", "Rol invalido.")
    Else
        On Error Resume Next
        Call Ejecutar("UPDATE TBL_USER SET USER_TYPE = ? WHERE ID_USER = ?", Array(CInt(nuevoRol), CLng(idObjetivo)))
        If Err.Number <> 0 Then
            Call Flash("error", "No fue posible actualizar el rol.")
            Err.Clear
        Else
            Call Flash("ok", "Rol actualizado a " & ValorCatalogo("1", nuevoRol) & ".")
        End If
        On Error GoTo 0
    End If
    Response.Redirect "admin.asp"
End If

' --------------------- Eliminar usuario ---------------------
If accion = "eliminar" And IsNumeric(idObjetivo) Then
    If CLng(idObjetivo) = idUser Then
        Call Flash("error", "No puedes eliminar tu propia cuenta.")
    Else
        On Error Resume Next
        ' Limpieza de dependencias
        Call Ejecutar("DELETE FROM TBL_HISTORY WHERE ID_USER = ?", Array(CLng(idObjetivo)))
        Call Ejecutar("DELETE FROM TBL_PLAYLIST_SONG WHERE ID_PLAYLIST IN (SELECT ID_PLAYLIST FROM TBL_PLAYLIST WHERE ID_USER = ?)", Array(CLng(idObjetivo)))
        Call Ejecutar("DELETE FROM TBL_PLAYLIST WHERE ID_USER = ?", Array(CLng(idObjetivo)))
        Call Ejecutar("DELETE FROM TBL_USER WHERE ID_USER = ?", Array(CLng(idObjetivo)))

        If Err.Number <> 0 Then
            Call Flash("error", "No fue posible eliminar el usuario: tiene registros asociados.")
            Err.Clear
        Else
            Call Flash("ok", "Usuario eliminado correctamente.")
        End If
        On Error GoTo 0
    End If
    Response.Redirect "admin.asp"
End If

' --------------------- Crear usuario (admin) ---------------------
If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
    Dim uNuevo, cNuevo, mNuevo, tNuevo, errA
    uNuevo = Trim(Request.Form("nuevo_usuario"))
    cNuevo = Trim(Request.Form("nuevo_clave"))
    mNuevo = Trim(Request.Form("nuevo_correo"))
    tNuevo = Trim(Request.Form("nuevo_tipo"))
    errA = ""

    If uNuevo = "" Or cNuevo = "" Or mNuevo = "" Then
        errA = "Usuario, contrasena y correo son obligatorios."
    ElseIf Len(uNuevo) < 4 Or Len(uNuevo) > 50 Then
        errA = "El usuario debe tener entre 4 y 50 caracteres."
    ElseIf Len(cNuevo) < 8 Then
        errA = "La contrasena debe tener al menos 8 caracteres."
    ElseIf InStr(mNuevo, "@") = 0 Then
        errA = "El correo ingresado no es valido."
    ElseIf tNuevo <> "0" And tNuevo <> "1" Then
        errA = "Debes seleccionar un rol valido."
    ElseIf CLng(Escalar("SELECT COUNT(*) FROM TBL_USER WHERE USERNAME = ?", Array(uNuevo))) > 0 Then
        errA = "Ese nombre de usuario ya existe."
    ElseIf CLng(Escalar("SELECT COUNT(*) FROM TBL_USER WHERE EMAIL = ?", Array(mNuevo))) > 0 Then
        errA = "Ese correo ya esta registrado."
    End If

    If errA = "" Then
        On Error Resume Next
        Call Ejecutar("INSERT INTO TBL_USER (USERNAME, PASSWORD, EMAIL, USER_TYPE) VALUES (?, ?, ?, ?)", _
                      Array(uNuevo, cNuevo, mNuevo, CInt(tNuevo)))
        If Err.Number <> 0 Then
            Call Flash("error", "No fue posible crear el usuario.")
            Err.Clear
        Else
            Call Flash("ok", "Usuario """ & uNuevo & """ creado con rol " & ValorCatalogo("1", tNuevo) & ".")
        End If
        On Error GoTo 0
    Else
        Call Flash("error", errA)
    End If
    Response.Redirect "admin.asp"
End If

' --------------------- Metricas del sistema ---------------------
Dim totUsuarios, totAdmins, totNormales, totCanciones, totAlbumes, totArtistas, totPlaylists, totRepro
totUsuarios  = Escalar("SELECT COUNT(*) FROM TBL_USER", Null)
totAdmins    = Escalar("SELECT COUNT(*) FROM TBL_USER WHERE USER_TYPE = 1", Null)
totNormales  = Escalar("SELECT COUNT(*) FROM TBL_USER WHERE USER_TYPE = 0", Null)
totCanciones = Escalar("SELECT COUNT(*) FROM TBL_SONG", Null)
totAlbumes   = Escalar("SELECT COUNT(*) FROM TBL_ALBUM", Null)
totArtistas  = Escalar("SELECT COUNT(*) FROM TBL_ARTIST", Null)
totPlaylists = Escalar("SELECT COUNT(*) FROM TBL_PLAYLIST", Null)
totRepro     = Escalar("SELECT ISNULL(SUM(PLAYS),0) FROM TBL_SONG", Null)
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Buscar usuarios...">
    </div>
    <div class="pm-flex" style="gap:12px;">
        <span class="pm-rol pm-rol-admin">MODO ADMIN</span>
        <button class="pm-btn pm-btn-primario pm-btn-sm" onclick="document.getElementById('pmModalUsuario').classList.add('abierto')">
            <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>
            Nuevo usuario
        </button>
    </div>
</div>

<% If FlashHay() Then %>
<div class="pm-alerta <%=H(FlashTipo())%>">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M20 6 9 17l-5-5"/></svg>
    <span><%=H(FlashMsg())%></span>
</div>
<% Call FlashLimpiar()
End If %>

<div class="pm-encabezado">
    <div>
        <span class="pm-etiqueta">Control total del sistema</span>
        <h1 class="pm-titulo">Panel de Administraci&oacute;n</h1>
        <p class="pm-subtitulo">Gesti&oacute;n de usuarios, roles y supervisi&oacute;n de la plataforma.</p>
    </div>
</div>

<div class="pm-metricas pm-mb">
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totUsuarios)%></div>
        <div class="pm-metrica-nombre">Usuarios totales</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor" style="color:var(--pm-rojo);"><%=Numero(totAdmins)%></div>
        <div class="pm-metrica-nombre">Administradores</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor" style="color:var(--pm-cian);"><%=Numero(totNormales)%></div>
        <div class="pm-metrica-nombre">Usuarios normales</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totCanciones)%></div>
        <div class="pm-metrica-nombre">Canciones</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totAlbumes)%></div>
        <div class="pm-metrica-nombre">&Aacute;lbumes</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totArtistas)%></div>
        <div class="pm-metrica-nombre">Artistas</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totPlaylists)%></div>
        <div class="pm-metrica-nombre">Playlists</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totRepro)%></div>
        <div class="pm-metrica-nombre">Reproducciones</div>
    </div>
</div>

<div class="pm-panel pm-mb">
    <div class="pm-panel-titulo">Cat&aacute;logo del sistema</div>
    <div style="overflow-x:auto;">
        <table style="width:100%;border-collapse:collapse;font-size:14px;">
            <thead>
                <tr style="border-bottom:1px solid var(--pm-borde);">
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">COD</th>
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">PADRE</th>
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">VALOR</th>
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">GRUPO</th>
                </tr>
            </thead>
            <tbody>
<%
Set rs = Consultar("SELECT c.ID_CATALOG, c.COD_CATALOG_PARENT, c.COD_CATALOG, c.VALUE, p.VALUE AS PADRE " & _
                   "FROM TBL_CATALOG c LEFT JOIN TBL_CATALOG p ON p.COD_CATALOG = c.COD_CATALOG_PARENT AND p.COD_CATALOG_PARENT = '' " & _
                   "ORDER BY c.ID_CATALOG ASC", Null)
Do While Not rs.EOF
%>
                <tr style="border-bottom:1px solid var(--pm-borde);">
                    <td style="padding:9px;color:var(--pm-rojo-claro);font-family:'Orbitron',sans-serif;font-size:12px;"><%=H(rs("COD_CATALOG"))%></td>
                    <td style="padding:9px;color:var(--pm-texto-3);"><%=If3(IsNull(rs("COD_CATALOG_PARENT")) Or CStr(rs("COD_CATALOG_PARENT")&"")="","&mdash;",H(rs("COD_CATALOG_PARENT")))%></td>
                    <td style="padding:9px;"><%=H(rs("VALUE"))%></td>
                    <td style="padding:9px;color:var(--pm-texto-2);"><%=If3(IsNull(rs("PADRE")),"&mdash;",H(rs("PADRE")))%></td>
                </tr>
<%
    rs.MoveNext
Loop
CerrarRs rs
%>
            </tbody>
        </table>
    </div>
</div>

<div class="pm-panel">
    <div class="pm-panel-titulo">Usuarios registrados</div>
    <div style="overflow-x:auto;">
        <table style="width:100%;border-collapse:collapse;font-size:14px;">
            <thead>
                <tr style="border-bottom:1px solid var(--pm-borde);">
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">ID</th>
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">USUARIO</th>
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">CORREO</th>
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">NACIMIENTO</th>
                    <th style="text-align:left;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">ROL</th>
                    <th style="text-align:right;padding:9px;font-family:'Orbitron',sans-serif;font-size:9.5px;letter-spacing:.2em;color:var(--pm-texto-3);">ACCIONES</th>
                </tr>
            </thead>
            <tbody>
<%
Set rs = Consultar("SELECT u.ID_USER, u.USERNAME, u.EMAIL, u.BIRTHDAY, u.USER_TYPE, u.USER_PHOTO, " & _
                   "(SELECT COUNT(*) FROM TBL_PLAYLIST p WHERE p.ID_USER = u.ID_USER) AS PLAYLISTS " & _
                   "FROM TBL_USER u ORDER BY u.ID_USER ASC", Null)

Do While Not rs.EOF
    Dim idU, nomU, mailU, cumpleU, tipoU, fotoU, playsU, esYo
    idU     = rs("ID_USER")
    nomU    = CStr(rs("USERNAME"))
    mailU   = CStr(rs("EMAIL"))
    cumpleU = rs("BIRTHDAY")
    tipoU   = rs("USER_TYPE")
    fotoU   = RutaRecurso(rs("USER_PHOTO"), "")
    playsU  = rs("PLAYLISTS")
    esYo    = (CLng(idU) = idUser)
%>
                <tr style="border-bottom:1px solid var(--pm-borde);" data-buscar="<%=H(nomU & " " & mailU)%>">
                    <td style="padding:9px;color:var(--pm-texto-3);font-family:'Orbitron',sans-serif;font-size:12px;"><%=H(idU)%></td>
                    <td style="padding:9px;">
                        <div class="pm-flex" style="gap:9px;">
                            <% If fotoU <> "" Then %>
                                <img src="<%=H(fotoU)%>" alt="" style="width:31px;height:31px;border-radius:50%;object-fit:cover;border:1px solid var(--pm-borde);" onerror="this.style.display='none';">
                            <% Else %>
                                <div class="pm-avatar-iniciales" style="width:31px;height:31px;font-size:11px;"><%=H(Iniciales(nomU))%></div>
                            <% End If %>
                            <span style="font-weight:600;">
                                <%=H(nomU)%>
                                <% If esYo Then %><span style="color:var(--pm-texto-3);font-size:12px;"> (t&uacute;)</span><% End If %>
                            </span>
                        </div>
                    </td>
                    <td style="padding:9px;color:var(--pm-texto-2);"><%=H(mailU)%></td>
                    <td style="padding:9px;color:var(--pm-texto-2);"><%=FechaCorta(cumpleU)%></td>
                    <td style="padding:9px;">
                        <span class="pm-rol <%=If3(CLng(tipoU)=1,"pm-rol-admin","pm-rol-usuario")%>">
                            <%=H(ValorCatalogo("1", CStr(tipoU)))%>
                        </span>
                    </td>
                    <td style="padding:9px;text-align:right;white-space:nowrap;">
                        <% If esYo Then %>
                            <span style="color:var(--pm-texto-3);font-size:12px;">sesi&oacute;n activa</span>
                        <% Else %>
                            <% If CLng(tipoU) = 1 Then %>
                                <a class="pm-btn pm-btn-sm" href="admin.asp?accion=rol&id=<%=H(idU)%>&valor=0" title="Convertir en Usuario Normal">&#8595; Usuario</a>
                            <% Else %>
                                <a class="pm-btn pm-btn-sm" href="admin.asp?accion=rol&id=<%=H(idU)%>&valor=1" title="Convertir en Administrador">&#8593; Admin</a>
                            <% End If %>
                            <a class="pm-btn pm-btn-sm" style="border-color:var(--pm-error);color:var(--pm-error);"
                               href="admin.asp?accion=eliminar&id=<%=H(idU)%>"
                               onclick="return confirm('¿Eliminar al usuario &quot;<%=H(nomU)%>&quot; y todos sus datos asociados?');">
                               Borrar
                            </a>
                        <% End If %>
                    </td>
                </tr>
<%
    rs.MoveNext
Loop
CerrarRs rs
%>
            </tbody>
        </table>
    </div>
</div>

<div id="pmSinResultados" class="pm-oculto pm-vacio pm-mt">
    <h3>Sin resultados</h3>
    <p>No hay usuarios que coincidan con tu busqueda.</p>
</div>

<!-- ================= MODAL NUEVO USUARIO ================= -->
<div class="pm-modal-fondo" id="pmModalUsuario">
    <div class="pm-modal">
        <button class="pm-modal-cerrar" onclick="document.getElementById('pmModalUsuario').classList.remove('abierto')">&times;</button>
        <h2 style="font-size:19px;margin-bottom:5px;">Nuevo usuario</h2>
        <p style="color:var(--pm-texto-2);font-size:13.5px;margin-bottom:20px;">Alta directa de usuario con rol asignado.</p>

        <form method="post" action="admin.asp">
            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="nuevo_usuario">Usuario</label>
                <input class="pm-campo" type="text" id="nuevo_usuario" name="nuevo_usuario" maxlength="50" required placeholder="Minimo 4 caracteres">
            </div>
            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="nuevo_correo">Correo</label>
                <input class="pm-campo" type="email" id="nuevo_correo" name="nuevo_correo" maxlength="50" required placeholder="usuario@epn.edu.ec">
            </div>
            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="nuevo_clave">Contrase&ntilde;a</label>
                <input class="pm-campo" type="text" id="nuevo_clave" name="nuevo_clave" maxlength="50" required placeholder="Minimo 8 caracteres">
            </div>
            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="nuevo_tipo">Rol asignado</label>
                <select class="pm-campo" id="nuevo_tipo" name="nuevo_tipo" required>
                    <option value="0">Usuario Normal &mdash; acceso de solo consulta</option>
                    <option value="1">Administrador &mdash; control total</option>
                </select>
            </div>
            <button class="pm-btn pm-btn-primario pm-btn-bloque" type="submit" style="margin-top:8px;">
                <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M19 8v6M22 11h-6"/></svg>
                Crear usuario
            </button>
        </form>
    </div>
</div>

<script>
/* Cierra modales al hacer clic fuera */
document.querySelectorAll('.pm-modal-fondo').forEach(function (m) {
    m.addEventListener('click', function (e) { if (e.target === m) m.classList.remove('abierto'); });
});
</script>

<!--#include file="includes/footer.asp" -->
